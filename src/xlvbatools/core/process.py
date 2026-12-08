"""
Excel Process Management
=========================
Utilities for detecting Excel and gracefully closing one targeted workbook.

These are standalone functions with no state -- safe to call from anywhere.
"""

import os
import subprocess
import time
import logging
import ctypes
from ctypes import wintypes
from typing import Any, Optional

from xlvbatools._compat import IS_WINDOWS

logger = logging.getLogger(__name__)

_SYNCHRONIZE = 0x00100000
_PROCESS_TERMINATE = 0x0001
_WAIT_OBJECT_0 = 0x00000000
_WAIT_ABANDONED_0 = 0x00000080
_WAIT_TIMEOUT = 0x00000102
_QS_ALLINPUT = 0x04FF
_SHUTDOWN_MUTEX_NAME = "Local\\xlvbatools-excel-shutdown-v1"

_REAL_WINDLL = getattr(ctypes, "WinDLL", None)


def _configure_kernel32(kernel32):
    kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel32.OpenProcess.restype = wintypes.HANDLE
    kernel32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
    kernel32.TerminateProcess.restype = wintypes.BOOL
    kernel32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    kernel32.WaitForSingleObject.restype = wintypes.DWORD
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    kernel32.CloseHandle.restype = wintypes.BOOL
    kernel32.CreateMutexW.argtypes = [
        ctypes.c_void_p, wintypes.BOOL, ctypes.c_wchar_p,
    ]
    kernel32.CreateMutexW.restype = wintypes.HANDLE
    kernel32.ReleaseMutex.argtypes = [wintypes.HANDLE]
    kernel32.ReleaseMutex.restype = wintypes.BOOL
    return kernel32


_kernel32: Any = None
_user32: Any = None

if IS_WINDOWS:
    _kernel32 = _configure_kernel32(ctypes.WinDLL("kernel32", use_last_error=True))
    _user32 = ctypes.WinDLL("user32", use_last_error=True)
    _user32.MsgWaitForMultipleObjects.argtypes = [
        wintypes.DWORD,
        ctypes.POINTER(wintypes.HANDLE),
        wintypes.BOOL,
        wintypes.DWORD,
        wintypes.DWORD,
    ]
    _user32.MsgWaitForMultipleObjects.restype = wintypes.DWORD


def _get_kernel32():
    if _kernel32 is not None and getattr(ctypes, "WinDLL", None) is _REAL_WINDLL:
        return _kernel32
    return _configure_kernel32(ctypes.WinDLL("kernel32", use_last_error=True))


def is_excel_running() -> bool:
    """Check if any Excel process is currently running."""
    if not IS_WINDOWS:
        return False
    try:
        output = subprocess.check_output(
            ["tasklist", "/fi", "IMAGENAME eq EXCEL.EXE"],
            text=True
        )
        return "EXCEL.EXE" in output
    except Exception:
        return False


def close_excel_gracefully(target_path: Optional[str] = None) -> bool:
    """
    Attempt to gracefully save and close open workbooks and quit
    running Excel instances via COM ROT (Running Object Table).

    If target_path is specified, only that specific workbook is closed.
    If the parent Excel instance has no other open workbooks after closing
    the target, that instance is quit. Unrelated workbooks are left untouched.

    Returns True if successful.
    """
    if not IS_WINDOWS:
        return True
    import win32com.client

    if target_path:
        target_path = os.path.abspath(target_path).lower()

    logger.info("Attempting graceful closure of existing Excel instances...")
    try:
        quit_hwnds = set()
        keep_hwnds = set()
        for _attempt in range(20):  # Safety limit to prevent infinite loop
            try:
                excel = win32com.client.GetActiveObject("Excel.Application")
            except Exception:
                # No active Excel instances registered in the ROT
                break

            try:
                hwnd = excel.Hwnd
            except Exception:
                hwnd = None

            if hwnd is not None:
                if hwnd in quit_hwnds:
                    # We already instructed this instance to quit. Wait for it to shut down.
                    time.sleep(0.2)
                    continue
                if hwnd in keep_hwnds:
                    # We already processed this instance and decided to keep it running.
                    # Since GetActiveObject will continue returning the same active object, we can stop.
                    break

            wbs = excel.Workbooks
            target_found = False
            unrelated_open = False

            for i in range(wbs.Count, 0, -1):
                try:
                    wb = wbs.Item(i)
                    wb_path = os.path.abspath(wb.FullName).lower()
                    if target_path and wb_path == target_path:
                        logger.info(f"Saving and closing target workbook: {wb.Name}")
                        wb.Close(SaveChanges=True)
                        target_found = True
                    elif target_path:
                        unrelated_open = True
                    else:
                        logger.info(f"Saving and closing workbook: {wb.Name}")
                        wb.Close(SaveChanges=True)
                except Exception as e:
                    logger.warning(f"Failed to close workbook: {e}")
                    return False

            if not target_path or (target_found and not unrelated_open):
                try:
                    excel.Quit()
                    logger.info("Quit Excel instance gracefully.")
                    if hwnd is not None:
                        quit_hwnds.add(hwnd)
                except Exception as e:
                    logger.warning(f"Failed to quit Excel: {e}")
                    return False
            else:
                if target_found and unrelated_open:
                    logger.info("Closed target workbook gracefully. Leaving Excel instance running for unrelated workbooks.")
                if hwnd is not None:
                    keep_hwnds.add(hwnd)

            time.sleep(0.3)
        return True
    except Exception as e:
        logger.warning(f"Error during graceful Excel closure: {e}")
        return False


def open_process_sync_handle(pid: int) -> Optional[int]:
    """Open a SYNCHRONIZE process handle for event-driven exit waiting."""
    if not IS_WINDOWS or _kernel32 is None:
        return None
    if not isinstance(pid, int) or isinstance(pid, bool) or pid <= 0:
        return None
    handle = _kernel32.OpenProcess(_SYNCHRONIZE, False, pid)
    return int(handle) if handle else None


def close_process_handle(handle: int) -> None:
    """Close a handle returned by ``open_process_sync_handle``."""
    if IS_WINDOWS and _kernel32 is not None and handle:
        _kernel32.CloseHandle(handle)


def wait_handle_or_message(handle: int, timeout_ms: int) -> int:
    """Wait for a process handle to signal OR a thread STA message to arrive.

    Returns 0 when the process exited, 1 when a window message is queued,
    or 0x102 (WAIT_TIMEOUT) when the slice elapsed.
    """
    if not IS_WINDOWS or _user32 is None:
        return 0x102
    handles = (wintypes.HANDLE * 1)(wintypes.HANDLE(handle))
    return int(_user32.MsgWaitForMultipleObjects(
        1, handles, False, max(0, int(timeout_ms)), _QS_ALLINPUT,
    ))


def is_process_running(pid: int) -> bool:
    """Check an exact PID through a bounded Win32 process handle."""
    if not IS_WINDOWS:
        return False
    if not isinstance(pid, int) or isinstance(pid, bool) or pid <= 0:
        return False

    kernel32 = _get_kernel32()
    handle = kernel32.OpenProcess(
        _SYNCHRONIZE, False, pid,
    )
    if not handle:
        # Access denied proves that a process currently owns the PID even when
        # the caller cannot query it. Other failures mean the PID is absent or
        # cannot be established as live.
        return ctypes.get_last_error() == 5
    try:
        # ExitProcess sets the exit code before signaling the process object.
        # Only a signaled handle proves termination is complete. An unknown
        # wait result must not certify clean shutdown either.
        return kernel32.WaitForSingleObject(handle, 0) != _WAIT_OBJECT_0
    finally:
        kernel32.CloseHandle(handle)


def kill_process_by_pid(pid: int) -> bool:
    """Terminate one exact PID and wait until its process handle is signaled."""
    if not IS_WINDOWS:
        return False
    if not isinstance(pid, int) or isinstance(pid, bool) or pid <= 0:
        return False

    kernel32 = _get_kernel32()
    handle = kernel32.OpenProcess(
        _PROCESS_TERMINATE | _SYNCHRONIZE, False, pid,
    )
    if not handle:
        return False
    try:
        if not kernel32.TerminateProcess(handle, 1):
            return False
        return int(kernel32.WaitForSingleObject(handle, 5000)) == _WAIT_OBJECT_0
    finally:
        kernel32.CloseHandle(handle)


class ShutdownGate:
    """Per-user Win32 named mutex coordinating concurrent Excel Quit teardown.

    Multiple Excel instances exiting simultaneously contend on shared per-user
    Office teardown state (including MsoAria / OTele SQLite telemetry and
    Floodgate metadata). Acquiring this bounded, STA-pumping gate around the
    Quit -> process-exit window serializes only that short teardown transition
    while allowing all workbook work, saves, and closes to run in parallel.
    """

    def __init__(self, name: str = _SHUTDOWN_MUTEX_NAME) -> None:
        self.name = name
        self._handle: Optional[int] = None
        self._acquired = False
        self._acquired_monotonic: Optional[float] = None
        self.hold_seconds: Optional[float] = None

    def acquire(
        self,
        timeout: float,
        *,
        pump: Any = None,
    ) -> dict[str, Any]:
        """Acquire the per-user mutex within ``timeout`` seconds without raising."""
        status: dict[str, Any] = {
            "acquired": False,
            "abandoned": False,
            "timed_out": False,
            "wait_seconds": 0.0,
        }
        if not IS_WINDOWS or timeout < 0:
            return status

        kernel32 = _get_kernel32()
        started = time.monotonic()
        try:
            handle = kernel32.CreateMutexW(None, False, self.name)
        except Exception as error:
            status["error"] = f"{type(error).__name__}: {error}"
            return status
        if not handle:
            status["error"] = f"CreateMutexW failed ({ctypes.get_last_error()})"
            return status

        self._handle = int(handle)
        deadline = started + timeout
        pump_active = callable(pump)
        try:
            while True:
                remaining = max(0.0, deadline - time.monotonic())
                slice_ms = max(0, int(min(0.1, remaining) * 1000))
                if _user32 is not None and pump_active:
                    res = wait_handle_or_message(self._handle, slice_ms)
                else:
                    res = int(kernel32.WaitForSingleObject(self._handle, slice_ms))

                if res == _WAIT_OBJECT_0:
                    acquired_at = time.monotonic()
                    self._acquired = True
                    self._acquired_monotonic = acquired_at
                    status["acquired"] = True
                    status["wait_seconds"] = acquired_at - started
                    return status
                if res == _WAIT_ABANDONED_0:
                    acquired_at = time.monotonic()
                    self._acquired = True
                    self._acquired_monotonic = acquired_at
                    status["acquired"] = True
                    status["abandoned"] = True
                    status["wait_seconds"] = acquired_at - started
                    logger.debug(
                        "Acquired abandoned Excel shutdown gate after prior worker termination"
                    )
                    return status
                if res == 1 and pump_active:
                    try:
                        pump()
                    except Exception:
                        pump_active = False
                    if time.monotonic() >= deadline:
                        status["timed_out"] = True
                        status["wait_seconds"] = time.monotonic() - started
                        return status
                    continue
                if res == _WAIT_TIMEOUT:
                    if pump_active:
                        try:
                            pump()
                        except Exception:
                            pump_active = False
                    if time.monotonic() >= deadline:
                        status["timed_out"] = True
                        status["wait_seconds"] = time.monotonic() - started
                        return status
                    continue
                status["error"] = f"Wait returned unexpected status {res:#x}"
                status["wait_seconds"] = time.monotonic() - started
                return status
        except Exception as error:
            status["error"] = f"{type(error).__name__}: {error}"
            status["wait_seconds"] = time.monotonic() - started
            return status

    def release(self) -> None:
        """Release the mutex if acquired and close its handle."""
        if not IS_WINDOWS:
            return
        kernel32 = _get_kernel32()
        handle = self._handle
        acquired = self._acquired
        acquired_at = self._acquired_monotonic
        self._handle = None
        self._acquired = False
        self._acquired_monotonic = None
        if acquired and acquired_at is not None:
            self.hold_seconds = max(0.0, time.monotonic() - acquired_at)
        if not handle:
            return
        try:
            if acquired:
                kernel32.ReleaseMutex(handle)
        except Exception:
            pass
        finally:
            try:
                kernel32.CloseHandle(handle)
            except Exception:
                pass
