"""
Excel COM Session Context Manager
===================================
Provides a safe, reusable context manager for all Excel COM operations.
Handles process cleanup, workbook opening, dialog protection, and graceful shutdown.

The session integrates the DialogWatchdog to automatically capture and dismiss
any pop-up dialogs (compile errors, MsgBox calls, runtime errors, file dialogs)
that would otherwise hang COM calls indefinitely.

Internal worker usage:
    from xlvbatools.core.session import ExcelSession

    with ExcelSession("path/to/workbook.xlsm") as session:
        # Access Excel application and workbook
        excel, wb = session.excel, session.wb

        # Run a macro safely (watchdog catches any dialogs)
        result = session.run_macro("MyMacro")

        # Check if any dialogs were captured
        if session.had_errors:
            print(session.error_summary)

        # Compile test with error location
        result = session.compile_test()
        if not result["success"]:
            for line in result["error_context"]:
                print(line)
"""

import gc
import ctypes
from datetime import date
from decimal import Decimal
import os
import time
import logging
import threading
import traceback
import uuid
import sys
from typing import TYPE_CHECKING, Any, Callable, Optional

from xlvbatools._compat import IS_WINDOWS, require_windows
from xlvbatools._version import __version__
from xlvbatools.core._shutdown_diagnostics import (
    collect_process_snapshot,
    compute_snapshot_delta,
    get_office_module_versions,
    get_pid_thread_ids,
    get_process_times,
    rejected_open_min_age_seconds,
    shutdown_diagnostics_enabled,
    shutdown_serialization_enabled,
    utc_now_iso,
)
from xlvbatools.core.process import (
    ShutdownGate,
    close_excel_gracefully,
    close_process_handle,
    is_excel_running,
    is_process_running,
    kill_process_by_pid,
    open_process_sync_handle,
    wait_handle_or_message,
)
from xlvbatools.errors import TrustCenterError

if TYPE_CHECKING:
    from xlvbatools.core.watchdog import DialogWatchdog

logger = logging.getLogger(__name__)
_REAL_IS_PROCESS_RUNNING = is_process_running
_REAL_TIME = time
_COM_BUSY_HRESULTS = frozenset({
    -2147418111,  # RPC_E_CALL_REJECTED (0x80010001)
    -2147417846,  # RPC_E_SERVERCALL_RETRYLATER (0x8001010A)
})
_EXCEL_CV_ERR_NA = -2146826246  # 0x800A07FA (CVErr(2042) / #N/A when 0 workbooks open)
_SHORT_SESSION_MIN_POST_STARTUP_SECONDS = 5.5
_QUIET_CPU_MS = 30.0
_SAMPLE_INTERVAL = 0.25
_POST_BURST_SAMPLES = 6
_MAX_BURST_TAIL = 5.0


def _excel_activity(pid: int) -> tuple[float, frozenset[int] | None] | None:
    times = get_process_times(pid)
    if times is None:
        return None
    return float(times["kernel_ms"]) + float(times["user_ms"]), get_pid_thread_ids(pid)


def _extract_hresult(error: BaseException) -> Optional[int]:
    """Return an integer COM HRESULT from an exception when available."""
    hresult = getattr(error, "hresult", None)
    if isinstance(hresult, int):
        return hresult
    args: tuple[Any, ...] = getattr(error, "args", ())
    if len(args) > 0 and isinstance(args[0], int):
        return args[0]
    return None


def _is_com_busy_error(error: BaseException) -> bool:
    """Return whether an exception is a transient COM busy/rejected HRESULT."""
    hresult = _extract_hresult(error)
    return hresult is not None and hresult in _COM_BUSY_HRESULTS


def _com_ref_counts() -> dict[str, int]:
    """Return pywin32 COM interface and gateway counts without creating proxies."""
    try:
        import pythoncom

        return {
            "interfaces": int(pythoncom._GetInterfaceCount()),
            "gateways": int(pythoncom._GetGatewayCount()),
        }
    except Exception:
        return {}

_ole32: Any = None
if IS_WINDOWS:
    _ole32 = ctypes.WinDLL("ole32")
    _ole32.CoGetApartmentType.argtypes = [
        ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_int)
    ]
    _ole32.CoGetApartmentType.restype = ctypes.c_long


def _release_dispatch_frames(error: BaseException) -> None:
    """Release pywin32 wrapper locals before Quit while retaining the exception stack."""
    pending = [error]
    seen = set()
    while pending:
        current = pending.pop()
        if id(current) in seen:
            continue
        seen.add(id(current))
        for frame, _ in traceback.walk_tb(current.__traceback__):
            module = frame.f_globals.get("__name__")
            if isinstance(module, str) and (
                module == "win32com.client" or module.startswith(("win32com.client.", "win32com.gen_py."))
            ):
                try:
                    frame.clear()
                except RuntimeError:
                    pass  # A reentrant callback can still be executing this frame.
        pending.extend(e for e in (current.__cause__, current.__context__) if e is not None)


def _macro_value(value):
    """Detach supported VBA return values while all COM proxies are still live."""
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, (date, Decimal)):
        return str(value)
    if isinstance(value, (tuple, list)):
        return [_macro_value(item) for item in value]
    raise TypeError(type(value).__name__)


class ExcelSession:
    workbook_path: str
    visible: bool
    save_on_exit: bool
    kill_on_enter: bool
    init_delay: float
    enable_watchdog: bool
    watchdog_poll_interval: float
    excel: Any
    wb: Any
    watchdog: Optional["DialogWatchdog"]
    excel_pid: Optional[int]
    """
    Context manager for safe Excel COM automation sessions with dialog protection.

    The watchdog thread runs in the background, polling for Win32 dialog windows
    every 250ms. When it finds one, it captures the dialog text (for diagnostics),
    then automatically dismisses it by clicking OK/Close/Cancel -- preventing the
    COM call from hanging forever.

    Parameters
    ----------
    workbook_path : str
        Path to the .xlsm workbook (relative or absolute).
    visible : bool
        Whether to make Excel visible (default False for headless).
    save_on_exit : bool
        Whether to save the workbook on context exit (default True).
    kill_on_enter : bool
        Whether to kill stale Excel processes on entry (default False).
    init_delay : float
        Seconds to let Excel initialize after Workbooks.Open returns or raises
        (default 1.5). A rejected open can leave Office startup work in progress.
    enable_watchdog : bool
        Whether to start the dialog watchdog (default True). Disable only for
        debugging when you want to see dialogs manually.
    watchdog_poll_interval : float
        How often (seconds) the watchdog polls for dialogs (default 0.25).
    read_only : bool
        Open the workbook read-only.
    allow_workbook_events : bool
        Permit workbook startup and worksheet events. The safe default is
        False; macro and workflow operations opt in explicitly.
    allow_macro_execution : bool
        Permit explicitly requested VBA execution after the workbook opens.
        Live compile testing enables this while keeping events suppressed.
    allow_vbe_visible : bool
        Permit the owned VBA editor frame to remain visible. Only the explicit
        interactive debugger opts in; headless operations continuously hide it.
    """

    def __init__(
        self,
        workbook_path: str,
        visible: bool = False,
        save_on_exit: bool = True,
        kill_on_enter: bool = False,
        init_delay: float = 1.5,
        enable_watchdog: bool = True,
        watchdog_poll_interval: float = 0.25,
        exit_grace_period: float = 20.0,
        terminate_owned_process: bool = True,
        on_excel_started: Optional[Callable[[int], None]] = None,
        read_only: bool = False,
        allow_workbook_events: bool = False,
        allow_macro_execution: bool = False,
        allow_vbe_visible: bool = False,
    ):
        require_windows("ExcelSession")

        self.workbook_path = os.path.abspath(workbook_path)
        self.visible = visible
        self.save_on_exit = save_on_exit
        self.kill_on_enter = kill_on_enter
        self.init_delay = init_delay
        self.enable_watchdog = enable_watchdog
        self.watchdog_poll_interval = watchdog_poll_interval
        self.exit_grace_period = max(0.0, exit_grace_period)
        self.terminate_owned_process = terminate_owned_process
        self.on_excel_started = on_excel_started
        self.read_only = read_only
        self.allow_workbook_events = allow_workbook_events
        self.allow_macro_execution = allow_macro_execution
        self.allow_vbe_visible = allow_vbe_visible

        self.excel = None
        self.wb = None
        self.watchdog = None
        self.excel_pid: Optional[int] = None
        self.excel_main_tid: Optional[int] = None
        self.excel_creation_filetime: Optional[int] = None
        self.excel_creation_utc: Optional[str] = None
        self.cleanup_result: dict[str, Any] = {
            "pid": None, "quit_requested": False, "exited_gracefully": False,
            "force_terminated": False, "still_running": False,
        }
        self.phase = "session_start"
        self._com_initialized = False
        self._com_thread_id: Optional[int] = None
        self._excel_started_monotonic: Optional[float] = None
        self._excel_ready_monotonic: Optional[float] = None
        self._workbook_open_finished_monotonic: Optional[float] = None
        self._excel_startup_seconds: Optional[float] = None
        self._workbook_open_seconds: Optional[float] = None
        self._init_delay_seconds: Optional[float] = None
        self._open_failed: bool = False
        self._macro_invoked = False
        self._last_activity: tuple[float, frozenset[int] | None] | None = None
        self._last_quiet_monotonic: Optional[float] = None
        self._last_non_quiet_monotonic: Optional[float] = None

    @staticmethod
    def _thread_has_com_apartment() -> bool:
        """Return whether COM is already initialized on the current thread."""
        if _ole32 is None:
            return False
        try:
            apartment_type = ctypes.c_int()
            qualifier = ctypes.c_int()
            return _ole32.CoGetApartmentType(
                ctypes.byref(apartment_type), ctypes.byref(qualifier)
            ) >= 0
        except Exception:
            return False

    def _initialize_com(self) -> None:
        """Enter a balanced STA apartment for this session."""
        if self._thread_has_com_apartment():
            logger.debug(
                f"Using caller-owned COM apartment on thread {threading.get_ident()}"
            )
            return
        import pythoncom

        pythoncom.CoInitialize()
        self._com_initialized = True
        self._com_thread_id = threading.get_ident()
        logger.debug(f"COM initialized on thread {self._com_thread_id}")

    def _uninitialize_com(self) -> None:
        """Leave the session's COM apartment on its owning thread."""
        if not self._com_initialized:
            return
        current_thread = threading.get_ident()
        if current_thread != self._com_thread_id:
            logger.error(
                f"COM teardown thread mismatch: initialized on {self._com_thread_id}, "
                f"exiting on {current_thread}"
            )
            return
        try:
            import pythoncom
            try:
                pythoncom.CoFreeUnusedLibraries()
            finally:
                pythoncom.CoUninitialize()
            logger.debug(f"COM uninitialized on thread {current_thread}")
        finally:
            self._com_initialized = False
            self._com_thread_id = None

    @staticmethod
    def _pump_shutdown_messages() -> None:
        """Service the current STA without consuming the caller's quit message."""
        import win32con
        import win32gui

        # Limit each batch so a busy queue cannot starve the exit deadline.
        for _ in range(64):
            available, message = win32gui.PeekMessage(0, 0, 0, win32con.PM_REMOVE)
            if not available:
                return
            if message[1] == win32con.WM_QUIT:
                win32gui.PostQuitMessage(message[2])
                return
            win32gui.TranslateMessage(message)
            win32gui.DispatchMessage(message)

    def _wait_for_excel_exit(
        self,
        timeout: float,
        *,
        diagnostic_snapshots: Optional[dict[str, Any]] = None,
        on_gate_release: Optional[Callable[[], None]] = None,
        gate_hold_seconds: float = 4.0,
    ) -> bool:
        """Observe process exit while allowing pending STA callbacks to finish."""
        if self.excel_pid is None:
            return False
        started = time.monotonic()
        deadline = started + timeout
        pump_messages = True
        use_handle_wait = (
            IS_WINDOWS
            and is_process_running is _REAL_IS_PROCESS_RUNNING
            and time is _REAL_TIME
        )
        handle = open_process_sync_handle(self.excel_pid) if use_handle_wait else None
        mid_wait_threshold = min(8.0, max(4.0, timeout * 0.5)) if timeout >= 4.0 else None
        mid_wait_captured = False
        gate_released = False
        try:
            while is_process_running(self.excel_pid):
                now = time.monotonic()
                elapsed = now - started
                remaining = deadline - now
                if (
                    on_gate_release is not None
                    and not gate_released
                    and elapsed >= gate_hold_seconds
                ):
                    gate_released = True
                    on_gate_release()
                if (
                    diagnostic_snapshots is not None
                    and use_handle_wait
                    and mid_wait_threshold is not None
                    and not mid_wait_captured
                    and elapsed >= mid_wait_threshold
                ):
                    mid_wait_captured = True
                    diagnostic_snapshots["mid_wait"] = collect_process_snapshot(
                        self.excel_pid,
                        expected_creation_filetime=self.excel_creation_filetime,
                        main_tid=self.excel_main_tid,
                        include_wct=True,
                        include_main_stack=True,
                    )
                    diagnostic_snapshots["mid_wait"]["elapsed_seconds"] = round(
                        elapsed, 3,
                    )
                if remaining <= 0:
                    # Exit may race the deadline. Keep this final observation in
                    # the return value instead of losing it to a later PID probe.
                    return not is_process_running(self.excel_pid)
                if pump_messages:
                    try:
                        self._pump_shutdown_messages()
                    except Exception as error:
                        self.cleanup_result.setdefault("details", {})[
                            "shutdown_message_pump_error"
                        ] = f"{type(error).__name__}: {error}"
                        logger.warning(f"Error pumping shutdown messages: {error}")
                        pump_messages = False
                slice_seconds = min(0.1, max(0.0, deadline - time.monotonic()))
                if handle is not None:
                    wait_res = wait_handle_or_message(handle, max(1, int(slice_seconds * 1000)))
                    if wait_res == 0:
                        return True
                else:
                    time.sleep(slice_seconds)
            return True
        finally:
            if handle is not None:
                close_process_handle(handle)

    def _startup_settle_min_age(self, *, had_open_workbook: bool) -> float:
        """Return the minimum post-startup Excel age before Quit, or 0.0 to skip.

        Measured from ``_excel_ready_monotonic`` (when ``DispatchEx`` returns
        and Excel's startup completes), so slow Excel launches under CPU load
        do not consume the settle window:

        - When ``Workbooks.Open`` fails (no opened workbook), Excel has only
          been live for ~1.7s post-startup; settle to
          ``rejected_open_min_age_seconds()`` (default 6.8s post-startup, ~8.5s
          total) plus a bounded CPU-burst-tail quiet check.
        - An opened workbook uses the short-session floor (5.5s). Past that
          floor only macro sessions still need a post-close quiet check. VBE
          teardown can overlap thread exits long after startup has finished.
        """
        origin = self._excel_ready_monotonic or self._excel_started_monotonic
        if not (
            IS_WINDOWS
            and self.excel is not None
            and self.excel_pid is not None
            and origin is not None
            and self.init_delay > 0
            and self.exit_grace_period > 0
            and is_process_running is _REAL_IS_PROCESS_RUNNING
            and time is _REAL_TIME
        ):
            return 0.0
        configured_min_age = rejected_open_min_age_seconds()
        if configured_min_age <= 0:
            return 0.0
        if not had_open_workbook:
            return min(configured_min_age, self.exit_grace_period)
        short_floor = min(
            _SHORT_SESSION_MIN_POST_STARTUP_SECONDS,
            configured_min_age,
            self.exit_grace_period,
        )
        post_startup_age = max(0.0, time.monotonic() - origin)
        if self._macro_invoked or post_startup_age < short_floor:
            return short_floor
        return 0.0

    def _settle_startup_before_quit(
        self,
        *,
        min_age: float,
        max_burst_tail: float = _MAX_BURST_TAIL,
        quiet_cpu_ms: float = _QUIET_CPU_MS,
        sample_interval: float = _SAMPLE_INTERVAL,
        min_quiet_samples: int = 2,
        post_burst_quiet_samples: int = _POST_BURST_SAMPLES,
        monitor_lead_seconds: float = 1.5,
    ) -> dict[str, Any]:
        """Check for Office startup or post-macro activity before Quit.

        Runs *before* acquiring ``ShutdownGate`` so concurrent workers settle
        in parallel without holding the cross-process shutdown mutex. Pumps STA
        messages and exits early if the owned Excel process exits on its own.

        Monitoring begins ``monitor_lead_seconds`` before ``min_age`` (zero
        extra latency if already quiet at the floor). Each sample checks both
        CPU delta (``<= quiet_cpu_ms``) and thread identity stability. If any
        burst or thread turnover is observed, ``post_burst_quiet_samples``
        consecutive quiet intervals (default 1.5s) are required before Quit so
        a brief 250ms lull inside a multi-phase Office burst does not trigger a
        premature ``MsoUninit`` collision.
        """
        settle_started = time.monotonic()
        origin = (
            self._excel_ready_monotonic
            if self._excel_ready_monotonic is not None
            else (
                self._excel_started_monotonic
                if self._excel_started_monotonic is not None
                else settle_started
            )
        )
        process_origin = (
            self._excel_started_monotonic
            if self._excel_started_monotonic is not None
            else origin
        )
        age_before = max(0.0, settle_started - origin)
        process_age_before = max(0.0, settle_started - process_origin)
        # For long macro sessions the startup floor and even its entire tail
        # can precede Workbook.Close. Sample from close in that case.
        target_deadline = max(settle_started, origin + max(0.0, min_age))
        tail_deadline = target_deadline + max(0.0, max_burst_tail)
        monitor_start = max(
            settle_started, target_deadline - max(0.0, monitor_lead_seconds),
        )
        use_handle_wait = (
            IS_WINDOWS
            and self.excel_pid is not None
            and is_process_running is _REAL_IS_PROCESS_RUNNING
            and time is _REAL_TIME
        )
        handle = (
            open_process_sync_handle(self.excel_pid)
            if use_handle_wait and self.excel_pid is not None
            else None
        )
        pump_active = True
        exited_during_settle = False
        burst_tail_polls = 0
        post_floor_polls = 0
        last_delta_cpu_ms: Optional[float] = None
        settled_quiet = False
        burst_detected = False
        burst_tail_timed_out = False
        cpu_sampling_available = False
        consecutive_quiet = 0
        last_non_quiet_monotonic: Optional[float] = None
        last_quiet_monotonic: Optional[float] = None
        samples: list[dict[str, Any]] = []

        def _wait_slice(until: float) -> bool:
            """Sleep/pump until ``until``; return False if Excel exited."""
            nonlocal pump_active, exited_during_settle
            while True:
                if self.excel_pid is not None and not is_process_running(self.excel_pid):
                    exited_during_settle = True
                    return False
                remaining = until - time.monotonic()
                if remaining <= 0:
                    return True
                if pump_active:
                    try:
                        self._pump_shutdown_messages()
                    except Exception:
                        pump_active = False
                slice_seconds = min(0.1, max(0.0, until - time.monotonic()))
                if slice_seconds <= 0:
                    return True
                if handle is not None:
                    wait_res = wait_handle_or_message(
                        handle, max(1, int(slice_seconds * 1000)),
                    )
                    if wait_res == 0:
                        exited_during_settle = True
                        return False
                else:
                    time.sleep(slice_seconds)

        try:
            # Phase A: sleep/pump until monitoring begins (monitor_lead_seconds
            # before the post-dispatch age floor).
            if time.monotonic() < monitor_start:
                _wait_slice(monitor_start)

            # Phase B: sample CPU + thread count across the tail of Phase A and
            # through the bounded burst-tail window until the required
            # continuous-quiet streak is satisfied past target_deadline.
            if (
                not exited_during_settle
                and self.excel_pid is not None
                and (max_burst_tail > 0 or time.monotonic() < target_deadline)
            ):
                previous = _excel_activity(self.excel_pid)
                if previous is not None:
                    cpu_sampling_available = True
                    prev_cpu, prev_threads = previous
                    while time.monotonic() < tail_deadline:
                        sample_end = min(tail_deadline, time.monotonic() + sample_interval)
                        if not _wait_slice(sample_end):
                            break
                        now = time.monotonic()
                        self._last_activity = _excel_activity(self.excel_pid)
                        if self._last_activity is None:
                            if not is_process_running(self.excel_pid):
                                exited_during_settle = True
                            break
                        cur_cpu, threads = self._last_activity
                        delta_cpu = max(0.0, cur_cpu - prev_cpu)
                        prev_cpu = cur_cpu
                        cur_tc = len(threads) if threads is not None else None
                        tc_delta: Optional[int] = (
                            cur_tc - len(prev_threads)
                            if cur_tc is not None and prev_threads is not None
                            else None
                        )
                        # An exiting thread can be replaced between samples
                        # without changing the count or consuming much CPU.
                        turnover = tc_delta is not None and threads != prev_threads
                        prev_threads = threads
                        burst_tail_polls += 1
                        if now >= target_deadline:
                            post_floor_polls += 1
                        last_delta_cpu_ms = round(delta_cpu, 3)
                        is_quiet = delta_cpu <= quiet_cpu_ms and not turnover
                        if is_quiet:
                            consecutive_quiet += 1
                            last_quiet_monotonic = now
                        else:
                            consecutive_quiet = 0
                            burst_detected = True
                            last_non_quiet_monotonic = now
                        if len(samples) < 64:
                            samples.append({
                                "post_dispatch_seconds": round(max(0.0, now - origin), 3),
                                "process_age_seconds": round(max(0.0, now - process_origin), 3),
                                "delta_cpu_ms": last_delta_cpu_ms,
                                "thread_count": cur_tc,
                                "thread_count_delta": tc_delta,
                                "thread_turnover": turnover,
                                "quiet": is_quiet,
                                "consecutive_quiet_samples": consecutive_quiet,
                            })
                        required = (
                            post_burst_quiet_samples
                            if burst_detected
                            else min_quiet_samples
                        )
                        if now >= target_deadline and consecutive_quiet >= required:
                            settled_quiet = True
                            break
                    if (
                        not settled_quiet
                        and not exited_during_settle
                        and time.monotonic() >= tail_deadline
                    ):
                        burst_tail_timed_out = True
                elif time.monotonic() < target_deadline:
                    _wait_slice(target_deadline)
        finally:
            if handle is not None:
                close_process_handle(handle)

        finished = time.monotonic()
        self._last_quiet_monotonic = last_quiet_monotonic
        self._last_non_quiet_monotonic = last_non_quiet_monotonic
        required_final = (
            post_burst_quiet_samples if burst_detected else min_quiet_samples
        )
        seconds_since_last_non_quiet = (
            round(max(0.0, finished - last_non_quiet_monotonic), 3)
            if last_non_quiet_monotonic is not None
            else None
        )
        return {
            "time_origin": "post_dispatch",
            "min_age_seconds": round(max(0.0, min_age), 3),
            "settle_seconds": round(max(0.0, finished - settle_started), 6),
            "excel_age_before_seconds": round(age_before, 3),
            "excel_age_after_seconds": round(max(0.0, finished - origin), 3),
            "post_dispatch_before_seconds": round(age_before, 3),
            "post_dispatch_after_seconds": round(max(0.0, finished - origin), 3),
            "process_age_before_seconds": round(process_age_before, 3),
            "process_age_after_seconds": round(max(0.0, finished - process_origin), 3),
            "burst_tail_polls": burst_tail_polls,
            "post_floor_polls": post_floor_polls,
            "consecutive_quiet_samples": consecutive_quiet,
            "required_quiet_samples": required_final,
            "burst_detected": burst_detected,
            "seconds_since_last_non_quiet": seconds_since_last_non_quiet,
            "last_delta_cpu_ms": last_delta_cpu_ms,
            "settled_quiet": settled_quiet,
            "burst_tail_timed_out": burst_tail_timed_out,
            "cpu_sampling_available": cpu_sampling_available,
            "exited_during_settle": exited_during_settle,
            "samples": samples,
        }

    def _acquire_shutdown_gate(self, gate: ShutdownGate, timeout: float) -> dict[str, Any]:
        """Recheck late Excel bursts while queued, never while holding the mutex."""
        # Rejected opens can resume Office startup work in the queue too.
        # Only sessions that performed the initial check have a baseline.
        if self._last_activity is None or self.excel_pid is None:
            return gate.acquire(timeout, pump=self._pump_shutdown_messages)

        pid = self.excel_pid
        checked = time.monotonic()
        deadline = checked + timeout
        rechecks = []

        def pump() -> None:
            nonlocal checked
            self._pump_shutdown_messages()
            now = time.monotonic()
            if now - checked < _SAMPLE_INTERVAL or now >= deadline:
                return
            checked = now
            previous = self._last_activity
            current = self._last_activity = _excel_activity(pid)
            if previous is None or current is None:
                return
            old_cpu, old_ids = previous
            cpu, ids = current
            turnover = ids is not None and old_ids is not None and ids != old_ids
            remaining = deadline - time.monotonic()
            if remaining <= 0 or (cpu - old_cpu <= _QUIET_CPU_MS and not turnover):
                return
            # A long queue can outlast the quiet period observed after close.
            # Let other workers take the gate while this process settles again.
            info = self._settle_startup_before_quit(
                min_age=0.0,
                max_burst_tail=min(_MAX_BURST_TAIL, remaining),
                min_quiet_samples=_POST_BURST_SAMPLES,
            )
            rechecks.append({
                "delta_cpu_ms": round(cpu - old_cpu, 3),
                "thread_turnover": turnover,
                "settled_quiet": info["settled_quiet"],
                "settle_seconds": info["settle_seconds"],
            })
            checked = time.monotonic()

        status = gate.acquire(timeout, pump=pump)
        if rechecks:
            status["activity_rechecks"] = rechecks
        return status

    def __enter__(self):
        import win32com.client

        if not os.path.exists(self.workbook_path):
            raise FileNotFoundError(f"Workbook not found: {self.workbook_path}")

        self._initialize_com()
        self._macro_invoked = False
        self._last_activity = None

        if self.kill_on_enter:
            if is_excel_running():
                # Attempt graceful closure of the target workbook first
                success = close_excel_gracefully(target_path=self.workbook_path)
                # Never terminate unrelated Excel processes as a fallback.
                if not success:
                    logger.warning("Could not close the stale target workbook; continuing without global termination")

        logger.info(f"Opening Excel session: {self.workbook_path}")
        # Use DispatchEx to ensure a new, isolated Excel instance is spawned.
        # Startup deliberately leaves the user's registry and add-in
        # configuration untouched.
        self._excel_started_monotonic = time.monotonic()
        try:
            self.excel = win32com.client.DispatchEx("Excel.Application")
        except Exception:
            self._uninitialize_com()
            raise

        self.phase = "workbook_open"
        try:
            import win32process
            main_tid, self.excel_pid = win32process.GetWindowThreadProcessId(self.excel.Hwnd)
            if not self.excel_pid:
                raise RuntimeError("Excel returned an invalid process ID")
            self.excel_main_tid = int(main_tid) if main_tid else None
            proc_times = get_process_times(self.excel_pid)
            if proc_times is not None:
                self.excel_creation_filetime = proc_times["creation_filetime"]
                self.excel_creation_utc = proc_times["creation_utc"]
            logger.info(f"Spawned Excel process with PID: {self.excel_pid}")
        except Exception as e:
            _release_dispatch_frames(e)
            try:
                self.excel.Quit()
            except Exception:
                pass
            finally:
                self.excel = None
                gc.collect()
                self._uninitialize_com()
            raise RuntimeError("Could not determine the spawned Excel PID; refusing to start an unscoped watchdog") from e

        try:
            if self.on_excel_started is not None:
                self.on_excel_started(self.excel_pid)

            if self.enable_watchdog:
                from xlvbatools.core.watchdog import DialogWatchdog
                self.watchdog = DialogWatchdog(
                    poll_interval=self.watchdog_poll_interval, timeout=600.0,
                    auto_dismiss=True, dismiss_strategy="ok", target_pid=self.excel_pid,
                    hide_vbe_main_window=not self.allow_vbe_visible,
                )
                self.watchdog.start()
            self.excel.Visible = self.visible
            self.excel.DisplayAlerts = False
            self.excel.EnableEvents = self.allow_workbook_events
            self.excel.AskToUpdateLinks = False
            self.excel.AutomationSecurity = 1 if self.allow_macro_execution else 3
            self._excel_ready_monotonic = time.monotonic()
            if self._excel_started_monotonic is not None:
                self._excel_startup_seconds = max(
                    0.0, self._excel_ready_monotonic - self._excel_started_monotonic,
                )
            open_started = time.monotonic()
            try:
                self.wb = self.excel.Workbooks.Open(
                    self.workbook_path,
                    UpdateLinks=0,
                    ReadOnly=self.read_only,
                    Notify=False,
                    AddToMru=False,
                    IgnoreReadOnlyRecommended=True,
                )
            except Exception:
                self._open_failed = True
                raise
            finally:
                open_finished = time.monotonic()
                self._workbook_open_finished_monotonic = open_finished
                self._workbook_open_seconds = max(0.0, open_finished - open_started)
                # Office queues background startup callbacks during Workbooks.Open
                # (VAL-02) that need Excel's main STA thread to be idle to finish.
                # Always honor init_delay immediately after Open returns or raises
                # before heavy VBA/COM work or Quit begins.
                if self.init_delay > 0:
                    init_started = time.monotonic()
                    time.sleep(self.init_delay)
                    self._init_delay_seconds = max(0.0, time.monotonic() - init_started)
                else:
                    self._init_delay_seconds = 0.0
        except Exception:
            self.__exit__(*sys.exc_info())
            raise

        # Check if any dialogs appeared during open
        if self.watchdog and self.watchdog.had_errors:
            logger.warning(f"Dialogs during workbook open:\n{self.watchdog.error_summary}")

        logger.info(f"Workbook opened: {os.path.basename(self.workbook_path)}")
        self.phase = "ready"
        return self

    def _capture_pre_teardown_state(self) -> dict[str, Any]:
        """Read primitive Excel/workbook flags without retaining any COM proxies."""
        state: dict[str, Any] = {}
        excel = self.excel
        wb = self.wb
        try:
            if excel is not None:
                workbooks = None
                workbooks_count: Optional[int] = None
                try:
                    workbooks = excel.Workbooks
                    count = getattr(workbooks, "Count", None)
                    if count is not None:
                        workbooks_count = int(count)
                        state["workbooks_count"] = workbooks_count
                except Exception:
                    pass
                finally:
                    workbooks = None
                for key, attr, coerce in (
                    ("calculation", "Calculation", int),
                    ("calculation_state", "CalculationState", int),
                    ("screen_updating", "ScreenUpdating", bool),
                    ("enable_events", "EnableEvents", bool),
                    ("display_alerts", "DisplayAlerts", bool),
                    ("interactive", "Interactive", bool),
                    ("ready", "Ready", bool),
                ):
                    if key == "calculation" and workbooks_count == 0:
                        # Excel returns CVErr(2042) / #N/A (-2146826246) for
                        # Application.Calculation when no workbook is open.
                        continue
                    try:
                        value = getattr(excel, attr)
                        if value is not None:
                            coerced = coerce(value)
                            if key == "calculation" and coerced == _EXCEL_CV_ERR_NA:
                                continue
                            state[key] = coerced
                    except Exception:
                        pass
            if wb is not None:
                for key, attr in (("wb_saved", "Saved"), ("wb_read_only", "ReadOnly")):
                    try:
                        value = getattr(wb, attr)
                        if value is not None:
                            state[key] = bool(value)
                    except Exception:
                        pass
        finally:
            excel = None
            wb = None
        return state

    def _call_teardown_step(
        self,
        func: Callable[[], Any],
        *,
        retry_window: float,
        step_name: str = "",
        retry_log: Optional[list[dict[str, Any]]] = None,
    ) -> Any:
        """Invoke a COM teardown step, retrying briefly on transient COM busy."""
        deadline: Optional[float] = None
        started: Optional[float] = None
        attempts = 0
        hresults: list[int] = []
        while True:
            attempts += 1
            try:
                result = func()
                if attempts > 1 and retry_log is not None:
                    retry_log.append({
                        "step": step_name or "teardown",
                        "attempts": attempts,
                        "hresults": list(hresults),
                        "retry_seconds": round(
                            time.monotonic() - (started or time.monotonic()), 4,
                        ),
                        "succeeded": True,
                    })
                return result
            except Exception as error:
                hresult = _extract_hresult(error)
                if not _is_com_busy_error(error) or retry_window <= 0:
                    if attempts > 1 and retry_log is not None:
                        if hresult is not None:
                            hresults.append(hresult)
                        retry_log.append({
                            "step": step_name or "teardown",
                            "attempts": attempts,
                            "hresults": list(hresults),
                            "retry_seconds": round(
                                time.monotonic() - (started or time.monotonic()), 4,
                            ),
                            "succeeded": False,
                        })
                    raise
                if hresult is not None:
                    hresults.append(hresult)
                now = time.monotonic()
                if deadline is None:
                    started = now
                    deadline = now + retry_window
                remaining = deadline - now
                if remaining <= 0:
                    if retry_log is not None:
                        retry_log.append({
                            "step": step_name or "teardown",
                            "attempts": attempts,
                            "hresults": list(hresults),
                            "retry_seconds": round(now - (started or now), 4),
                            "succeeded": False,
                        })
                    raise
                _release_dispatch_frames(error)
                try:
                    self._pump_shutdown_messages()
                except Exception:
                    pass
                time.sleep(min(0.1, remaining))

    def __exit__(self, exc_type, exc_val, exc_tb):
        shutdown_started = time.monotonic()
        teardown_enter_utc = utc_now_iso()
        verbose_diag = shutdown_diagnostics_enabled()
        details = self.cleanup_result.setdefault("details", {})
        details["xlvbatools_version"] = __version__
        phase_timings: dict[str, Any] = {}
        if self._excel_startup_seconds is not None:
            phase_timings["excel_startup_seconds"] = round(self._excel_startup_seconds, 6)
            details["excel_startup_seconds"] = phase_timings["excel_startup_seconds"]
        if self._workbook_open_seconds is not None:
            phase_timings["workbook_open_seconds"] = round(self._workbook_open_seconds, 6)
            details["workbook_open_seconds"] = phase_timings["workbook_open_seconds"]
        if self._init_delay_seconds is not None:
            phase_timings["init_delay_seconds"] = round(self._init_delay_seconds, 6)
            details["init_delay_seconds"] = phase_timings["init_delay_seconds"]
        retry_log: list[dict[str, Any]] = []
        diagnostic_snapshots: dict[str, Any] = {}
        had_open_workbook = self.wb is not None
        settle_info: Optional[dict[str, Any]] = None

        if exc_val is not None:
            _release_dispatch_frames(exc_val)

        pre_teardown_state = self._capture_pre_teardown_state()

        # pywin32 wrappers can participate in cycles (especially VBE,
        # Names/RefersToRange, and pytest assertion temporaries). Finalize
        # those proxies while their Excel RPC server is still alive. Waiting
        # until after Workbook.Close/Application.Quit produces misleading
        # 0x800706ba finalizer diagnostics even when cleanup succeeds.
        gc.collect()
        gc.collect()

        teardown_retry_window = (
            min(5.0, max(1.0, self.exit_grace_period / 4.0))
            if self.exit_grace_period > 0
            else 0.0
        )

        # Keep error text, not exception objects: their traceback frames can
        # retain Application/Workbook proxies and prevent Excel from exiting.
        close_error: Optional[str] = None
        close_hresult: Optional[int] = None
        save_error: Optional[str] = None
        save_hresult: Optional[int] = None
        quit_error: Optional[str] = None
        quit_hresult: Optional[int] = None
        shutdown_workbook = None
        sentinel_error: Optional[str] = None
        sentinel_diag: dict[str, Any] = {
            "workbook_created": False,
            "prepare_started_utc": None,
            "prepare_seconds": None,
            "release_utc": None,
        }
        # Keep Excel alive while closing its last workbook and releasing its
        # proxies. A failed Open has no target to close or protect this way.
        if self.excel is not None:
            sentinel_started = time.monotonic()
            sentinel_diag["prepare_started_utc"] = utc_now_iso()

            def _prepare_sentinel() -> Any:
                self.excel.EnableEvents = False
                self.excel.DisplayAlerts = False
                try:
                    if hasattr(self.excel, "CutCopyMode"):
                        self.excel.CutCopyMode = False
                except Exception:
                    pass
                if self.wb is not None:
                    sentinel = self.excel.Workbooks.Add()
                    sentinel.Saved = True
                    return sentinel
                return None

            try:
                shutdown_workbook = self._call_teardown_step(
                    _prepare_sentinel,
                    retry_window=teardown_retry_window,
                    step_name="prepare_sentinel",
                    retry_log=retry_log,
                )
                sentinel_diag["workbook_created"] = shutdown_workbook is not None
            except Exception as error:
                sentinel_error = f"{type(error).__name__}: {error}"
                logger.warning(f"Error preparing Excel shutdown workbook: {sentinel_error}")
                shutdown_workbook = None
            finally:
                sentinel_elapsed = round(time.monotonic() - sentinel_started, 6)
                phase_timings["sentinel_seconds"] = sentinel_elapsed
                sentinel_diag["prepare_seconds"] = sentinel_elapsed
        try:
            if self.wb is not None:
                if self.save_on_exit and exc_type is None:
                    save_started = time.monotonic()
                    try:
                        self.wb.Save()
                        logger.info("Workbook saved")
                    except Exception as e:
                        save_error = str(e) or type(e).__name__
                        save_hresult = _extract_hresult(e)
                        logger.error(f"Error saving workbook: {e}")
                    finally:
                        phase_timings["workbook_save_seconds"] = round(
                            time.monotonic() - save_started, 6,
                        )
                else:
                    try:
                        if hasattr(self.wb, "Saved"):
                            self.wb.Saved = True
                    except Exception:
                        pass
                close_started = time.monotonic()
                try:
                    self._call_teardown_step(
                        lambda: self.wb.Close(False),
                        retry_window=teardown_retry_window,
                        step_name="workbook_close",
                        retry_log=retry_log,
                    )
                finally:
                    phase_timings["workbook_close_seconds"] = round(
                        time.monotonic() - close_started, 6,
                    )
                pid_suffix = f" (PID: {self.excel_pid})" if self.excel_pid else ""
                logger.info(f"Workbook closed{pid_suffix}")
        except Exception as e:
            close_error = str(e) or type(e).__name__
            close_hresult = _extract_hresult(e)
            logger.warning(f"Error closing workbook: {e}")
        finally:
            self.wb = None
            gc.collect()

        settle_min_age = self._startup_settle_min_age(
            had_open_workbook=had_open_workbook,
        )
        if settle_min_age > 0:
            settle_info = self._settle_startup_before_quit(
                min_age=settle_min_age,
            )
            phase_timings["startup_settle_seconds"] = settle_info["settle_seconds"]
            details["startup_settle_seconds"] = settle_info["settle_seconds"]
        else:
            phase_timings["startup_settle_seconds"] = 0.0

        # Coordinate the Application.Quit -> process-exit window across
        # concurrent xlvbatools workers on the same Windows logon session so
        # exiting Excel processes do not contend on shared per-user Office
        # teardown state (MsoAria / OTele SQLite telemetry and Floodgate).
        use_native_gate = (
            IS_WINDOWS
            and self.excel_pid is not None
            and self.exit_grace_period > 0
            and is_process_running is _REAL_IS_PROCESS_RUNNING
            and time is _REAL_TIME
            and shutdown_serialization_enabled()
        )
        gate: Optional[ShutdownGate] = ShutdownGate() if use_native_gate else None
        gate_status: Optional[dict[str, Any]] = None
        if gate is not None:
            gate_timeout = min(15.0, max(5.0, self.exit_grace_period * 0.75))
            gate_status = self._acquire_shutdown_gate(gate, gate_timeout)
            phase_timings["shutdown_gate_wait_seconds"] = round(
                float(gate_status.get("wait_seconds", 0.0)), 6,
            )

        quit_requested = False
        shutdown_method = None
        com_refs_before_uninit: dict[str, int] = {}
        com_refs_after_uninit: dict[str, int] = {}
        exited_gracefully = False
        exit_wait_seconds: Optional[float] = None
        excel_exit_utc: Optional[str] = None
        office_module_versions: dict[str, str] = {}
        use_native_probe = (
            IS_WINDOWS
            and self.excel_pid is not None
            and is_process_running is _REAL_IS_PROCESS_RUNNING
            and time is _REAL_TIME
        )
        if verbose_diag and use_native_probe and self.excel_pid is not None:
            office_module_versions = get_office_module_versions(self.excel_pid)
        try:
            # Excel's SDI HWND belongs to a workbook window. WM_CLOSE can close
            # that window without quitting the automation server, and posting
            # WM_QUIT to its thread bypasses Excel's application shutdown path.
            # Release child proxies while the sentinel keeps the server alive,
            # then explicitly quit the owned Application before releasing COM.
            quit_dispatch = None
            if self.excel is not None:
                try:
                    # Retain only IDispatch for the final call. The dynamic wrapper
                    # also owns type-info proxies that can raise native RPC errors
                    # if finalized after Quit has disconnected the Excel server.
                    quit_dispatch = self.excel._oleobj_
                    quit_dispid = self._call_teardown_step(
                        lambda: quit_dispatch.GetIDsOfNames("Quit"),
                        retry_window=teardown_retry_window,
                        step_name="quit_dispid",
                        retry_log=retry_log,
                    )
                    self.excel = None
                    gc.collect()
                    gc.collect()
                    if shutdown_workbook is not None:
                        shutdown_workbook = None
                        sentinel_diag["release_utc"] = utc_now_iso()
                    gc.collect()
                    gc.collect()
                    quit_started = time.monotonic()
                    if self._excel_started_monotonic is not None:
                        age_at_quit = round(
                            max(0.0, quit_started - self._excel_started_monotonic), 6,
                        )
                        phase_timings["excel_age_at_quit_seconds"] = age_at_quit
                        phase_timings["process_age_at_quit_seconds"] = age_at_quit
                        details["excel_age_at_quit_seconds"] = age_at_quit
                        details["process_age_at_quit_seconds"] = age_at_quit
                    if self._excel_ready_monotonic is not None:
                        post_dispatch_quit = round(
                            max(0.0, quit_started - self._excel_ready_monotonic), 6,
                        )
                        phase_timings["post_dispatch_age_at_quit_seconds"] = post_dispatch_quit
                        details["post_dispatch_age_at_quit_seconds"] = post_dispatch_quit
                    if self._workbook_open_finished_monotonic is not None:
                        post_open_quit = round(
                            max(0.0, quit_started - self._workbook_open_finished_monotonic), 6,
                        )
                        phase_timings["post_open_age_at_quit_seconds"] = post_open_quit
                    if self._last_quiet_monotonic is not None:
                        phase_timings["quiet_to_quit_seconds"] = round(
                            max(0.0, quit_started - self._last_quiet_monotonic), 6,
                        )
                    if self._last_non_quiet_monotonic is not None:
                        phase_timings["seconds_since_last_burst_at_quit"] = round(
                            max(0.0, quit_started - self._last_non_quiet_monotonic), 6,
                        )
                    try:
                        self._call_teardown_step(
                            lambda: quit_dispatch.Invoke(quit_dispid, 0, 1, 0),
                            retry_window=teardown_retry_window,
                            step_name="application_quit",
                            retry_log=retry_log,
                        )
                    finally:
                        details["quit_call_seconds"] = time.monotonic() - quit_started
                        phase_timings["quit_call_seconds"] = round(
                            details["quit_call_seconds"], 6,
                        )
                    quit_requested = True
                    shutdown_method = "application_quit_after_ordered_com_release"
                except Exception as error:
                    quit_error = f"{type(error).__name__}: {error}"
                    quit_hresult = _extract_hresult(error)
                    self.cleanup_result.setdefault("details", {})["shutdown_quit_error"] = (
                        quit_error
                    )
                    logger.warning(f"Error quitting Excel: {error}")
                finally:
                    if shutdown_workbook is not None:
                        shutdown_workbook = None
                    self.excel = None
                    quit_dispatch = None
                    gc.collect()
                    gc.collect()

            if sentinel_error is not None:
                details = self.cleanup_result.setdefault("details", {})
                details["shutdown_sentinel_error"] = sentinel_error
            elif shutdown_method is not None:
                details = self.cleanup_result.setdefault("details", {})
                details["shutdown_method"] = shutdown_method

            self.cleanup_result.update({"pid": self.excel_pid, "quit_requested": quit_requested})

            # Release this session's COM apartment before waiting for the out-of-
            # process Excel server. When the caller owns the apartment, retain its
            # ownership but still ask pywin32 to release unused COM libraries.
            # Waiting first can leave Excel alive until the grace deadline even
            # though Workbook.Close and Application.Quit both succeeded.
            gc.collect()
            gc.collect()
            com_refs_before_uninit = _com_ref_counts()
            uninit_started = time.monotonic()
            if self._com_initialized:
                self._uninitialize_com()
            else:
                try:
                    import pythoncom
                    pythoncom.CoFreeUnusedLibraries()
                except Exception:
                    pass
            phase_timings["com_uninit_seconds"] = round(
                time.monotonic() - uninit_started, 6,
            )
            com_refs_after_uninit = _com_ref_counts()

            if self.excel_pid is not None:
                wait_started = time.monotonic()
                exited_gracefully = self._wait_for_excel_exit(
                    self.exit_grace_period,
                    diagnostic_snapshots=diagnostic_snapshots,
                    on_gate_release=gate.release if gate is not None else None,
                    gate_hold_seconds=min(4.0, self.exit_grace_period),
                )
                if gate is not None:
                    gate.release()
                exit_wait_seconds = time.monotonic() - wait_started
                details["grace_period_seconds"] = self.exit_grace_period
                details["exit_wait_seconds"] = exit_wait_seconds
                phase_timings["exit_wait_seconds"] = round(exit_wait_seconds, 6)
                if self.exit_grace_period > 0:
                    phase_timings["grace_utilization_ratio"] = round(
                        exit_wait_seconds / self.exit_grace_period, 4,
                    )
                self.cleanup_result["exited_gracefully"] = exited_gracefully
                if not exited_gracefully:
                    if use_native_probe:
                        if not office_module_versions:
                            office_module_versions = get_office_module_versions(
                                self.excel_pid,
                            )
                        diagnostic_snapshots["pre_terminate"] = collect_process_snapshot(
                            self.excel_pid,
                            expected_creation_filetime=self.excel_creation_filetime,
                            main_tid=self.excel_main_tid,
                            include_wct=True,
                            include_main_stack=True,
                        )
                        diagnostic_snapshots["pre_terminate"]["elapsed_seconds"] = round(
                            exit_wait_seconds, 3,
                        )
                    if self.terminate_owned_process:
                        logger.warning(f"Excel PID {self.excel_pid} did not exit; terminating the owned process")
                        self.cleanup_result["force_terminated"] = kill_process_by_pid(self.excel_pid)
                        self._wait_for_excel_exit(max(1.0, self.exit_grace_period))
                excel_exit_utc = utc_now_iso()
                self.cleanup_result["still_running"] = is_process_running(self.excel_pid)
                if self.cleanup_result["still_running"]:
                    logger.error(f"Cleanup failed: owned Excel PID {self.excel_pid} is still running")
        finally:
            if gate is not None:
                gate.release()
                if gate.hold_seconds is not None:
                    hold_rounded = round(gate.hold_seconds, 6)
                    phase_timings["shutdown_gate_hold_seconds"] = hold_rounded
                    if gate_status is not None:
                        gate_status["hold_seconds"] = hold_rounded

        # Application.Quit can return before Excel/VBE posts its final modal
        # shutdown prompt. Keep the PID-scoped watchdog alive throughout the
        # graceful-exit window (and any exact-PID fallback) so that late
        # compiler prompts are captured and dismissed instead of pinning the
        # process until forced termination.
        if self.watchdog is not None:
            events = self.watchdog.stop()
            if events:
                logger.info(f"Watchdog captured {len(events)} dialog(s) during session:")
                for event in events:
                    logger.info(f"  {event}")
        if close_error is not None:
            self.cleanup_result["workbook_close_error"] = close_error
        if save_error is not None:
            self.cleanup_result["workbook_save_error"] = save_error

        shutdown_seconds = time.monotonic() - shutdown_started
        details["shutdown_seconds"] = shutdown_seconds
        phase_timings["shutdown_seconds"] = round(shutdown_seconds, 6)

        if gate_status is not None and (
            verbose_diag
            or float(gate_status.get("wait_seconds", 0.0)) >= 0.005
            or gate_status.get("timed_out")
            or gate_status.get("abandoned")
            or gate_status.get("error")
        ):
            details["shutdown_gate"] = gate_status
        if retry_log:
            details["teardown_retries"] = retry_log

        should_attach_diagnostics = bool(
            verbose_diag
            or (self.excel_pid is not None and not exited_gracefully)
            or self.cleanup_result.get("force_terminated")
            or self.cleanup_result.get("still_running")
            or close_error is not None
            or save_error is not None
            or sentinel_error is not None
            or quit_error is not None
            or bool(retry_log)
            or (exit_wait_seconds is not None and exit_wait_seconds >= 8.0)
        )
        if should_attach_diagnostics:
            hresults_summary = {
                key: value
                for key, value in (
                    ("workbook_save_hresult", save_hresult),
                    ("workbook_close_hresult", close_hresult),
                    ("shutdown_quit_hresult", quit_hresult),
                )
                if value is not None
            }
            snapshot_delta = compute_snapshot_delta(
                diagnostic_snapshots.get("mid_wait"),
                diagnostic_snapshots.get("pre_terminate"),
            )
            shutdown_diag: dict[str, Any] = {
                "xlvbatools_version": __version__,
                "excel_pid": self.excel_pid,
                "excel_main_tid": self.excel_main_tid,
                "excel_creation_utc": self.excel_creation_utc,
                "teardown_enter_utc": teardown_enter_utc,
                "excel_exit_utc": excel_exit_utc,
                "open_failed": self._open_failed,
                "timings": phase_timings,
                "sentinel": sentinel_diag,
                "pre_teardown_excel_state": pre_teardown_state,
                "com_refs_before_uninit": com_refs_before_uninit,
                "com_refs_after_uninit": com_refs_after_uninit,
                "hresults": hresults_summary,
                "teardown_retries": retry_log,
                "shutdown_gate": gate_status,
                "process_snapshots": diagnostic_snapshots,
            }
            if office_module_versions:
                shutdown_diag["office_module_versions"] = office_module_versions
            if settle_info is not None:
                shutdown_diag["startup_settle"] = settle_info
            if snapshot_delta is not None:
                shutdown_diag["process_snapshot_delta"] = snapshot_delta
            details["shutdown_diagnostics"] = shutdown_diag
        return False  # Don't suppress exceptions

    def save(self) -> None:
        """Explicitly save the currently open workbook."""
        if self.wb is None:
            raise RuntimeError("Workbook is not open")
        self.phase = "workbook_save"
        self.wb.Save()

    # -- Convenience Properties --

    @property
    def had_dialogs(self) -> bool:
        """True if any dialog was captured during this session."""
        return self.watchdog is not None and self.watchdog.had_dialogs

    @property
    def had_errors(self) -> bool:
        """True if any compile/runtime error dialog was captured."""
        return self.watchdog is not None and self.watchdog.had_errors

    @property
    def error_summary(self) -> str:
        """Human-readable summary of error dialogs, or empty string."""
        if self.watchdog is None:
            return ""
        return self.watchdog.error_summary

    @property
    def dialog_events(self) -> list:
        """All captured dialog events."""
        if self.watchdog is None:
            return []
        return self.watchdog.events

    @property
    def vb_project(self):
        """
        Get the workbook's VBProject object with programmatic access trust checks.
        """
        if self.wb is None:
            raise ValueError("Workbook is not open")
        try:
            return self.wb.VBProject
        except Exception as e:
            err_str = str(e).lower()
            if "programmatic access" in err_str or "not trusted" in err_str or "0x800a03ec" in err_str:
                raise TrustCenterError(
                    "Programmatic access to Visual Basic Project is not trusted in Excel.\n"
                    "To enable this, go to: Excel Options -> Trust Center -> Trust Center Settings "
                    "-> Macro Settings -> check 'Trust access to the VBA project object model'."
                ) from e
            raise

    # -- Macro Execution with Dialog Protection --

    def run_macro(self, macro_name: str, timeout: float = 120.0) -> dict:
        """
        Run a VBA macro with full dialog protection.

        If the macro triggers a dialog (compile error, MsgBox, runtime error),
        the watchdog dismisses it and the method returns with error details
        instead of hanging forever.

        Note: The ``timeout`` parameter is reserved for future use. Excel's
        ``Application.Run`` is a blocking COM call that cannot be externally
        interrupted. The dialog watchdog handles the most common hang scenario
        (modal dialogs blocking the COM thread).

        Returns
        -------
        dict
            Keys: success, elapsed_seconds, error, dialog_events
        """
        pre_sequence = 0
        if self.watchdog:
            pre_sequence = max((event.sequence for event in self.watchdog.events), default=0)

        t0 = time.monotonic()
        try:
            # Run can enter VBA and then raise. Both paths need the check.
            self._macro_invoked = True
            raw_value = self.excel.Run(macro_name)
            try:
                returned = {"return_value": _macro_value(raw_value)}
            except TypeError as error:
                returned = {"return_value_omitted": str(error)}
            finally:
                raw_value = None
            elapsed = time.monotonic() - t0

            # Check if watchdog caught anything during the run
            new_events = []
            if self.watchdog:
                all_events = self.watchdog.events
                new_events = [event for event in all_events if event.sequence > pre_sequence]

            result = {
                **returned,
                "success": not any(
                    e.dialog_type in ("compile_error", "runtime_error", "vb_error")
                    for e in new_events
                ),
                "elapsed_seconds": elapsed,
                "run_id": str(uuid.uuid4()),
                "macro": macro_name,
                "phase": "macro_execution",
                "dialog_events": [e.to_dict() for e in new_events],
                "cleanup": self.cleanup_result,
            }
            if not result["success"]:
                result["primary_error"] = self._primary_error(new_events, None)

            if new_events:
                logger.warning(
                    f"{macro_name} completed but {len(new_events)} dialog(s) were dismissed"
                )
                for e in new_events:
                    logger.warning(f"  {e}")

            return result

        except Exception as e:
            elapsed = time.monotonic() - t0
            error_msg = str(e)

            # Enrich error message with watchdog data
            new_events = []
            if self.watchdog:
                all_events = self.watchdog.events
                new_events = [event for event in all_events if event.sequence > pre_sequence]

            if new_events:
                dialog_text = "; ".join(
                    f"[{ev.dialog_type}] {ev.text}" for ev in new_events
                )
                error_msg = f"{error_msg} | Dialogs captured: {dialog_text}"

            logger.error(f"{macro_name} failed after {elapsed:.2f}s: {error_msg}")
            return {
                "success": False,
                "elapsed_seconds": elapsed,
                "run_id": str(uuid.uuid4()),
                "macro": macro_name,
                "phase": "macro_execution",
                "error": error_msg,
                "com_error": self._com_error(e),
                "primary_error": self._primary_error(new_events, e),
                "dialog_events": [e.to_dict() for e in new_events],
                "cleanup": self.cleanup_result,
            }

    @staticmethod
    def _com_error(error: Exception) -> dict:
        hresult = getattr(error, "hresult", None)
        message = getattr(error, "strerror", None) or str(error)
        return {"hresult": hresult, "message": message}

    @staticmethod
    def _primary_error(events: list, error: Optional[Exception]) -> str:
        for event in events:
            if event.dialog_type in ("runtime_error", "compile_error", "vb_error") and event.text:
                return event.text
        if error is not None:
            excepinfo = getattr(error, "excepinfo", None)
            if excepinfo and len(excepinfo) > 2 and excepinfo[2]:
                return str(excepinfo[2])
            return str(error)
        return ""

    # -- Compile Test --

    def compile_test(self) -> dict:
        """
        Trigger VBE compilation and capture any compile error details.

        Returns a dict with:
        - success: bool
        - errors: list of error details
        - error_module: str (module name where error occurred)
        - error_line: int (line number of error)
        - error_context: list[str] (surrounding code with >>> marker)
        """
        from xlvbatools.core.watchdog import compile_test_with_watchdog
        return compile_test_with_watchdog(self.excel, self.wb, self.watchdog)

    # -- Named Range Helpers --

    def set_named_range(self, name: str, value, strict: bool = False) -> bool:
        """Set a named range value. Returns True on success."""
        name_obj = None
        rng = None
        try:
            name_obj = self.wb.Names(name)
            rng = name_obj.RefersToRange
            rng.Value = value
            logger.info(f"Set {name} = {value}")
            return True
        except Exception as e:
            if strict:
                raise KeyError(f"Could not set named range '{name}': {e}") from e
            logger.warning(f"Could not set named range '{name}': {e}")
            return False
        finally:
            rng = None
            name_obj = None

    def get_named_range(self, name: str, default=None):
        """Read a named range value, returning ``default`` if absent."""
        name_obj = None
        rng = None
        try:
            name_obj = self.wb.Names(name)
            rng = name_obj.RefersToRange
            return rng.Value
        except Exception:
            return default
        finally:
            rng = None
            name_obj = None
