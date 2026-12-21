"""Regression coverage for Excel shutdown after rejected opens and macro calls."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import hashlib
import os
from pathlib import Path
import shutil
import sys
from types import SimpleNamespace
import zipfile

import pytest

from xlvbatools import MacroStep, Project
from xlvbatools._version import __version__


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _fake_excel(*, Quit, **attributes):
    return SimpleNamespace(
        _oleobj_=SimpleNamespace(
            GetIDsOfNames=lambda name: 302,
            Invoke=lambda dispid, lcid, flags, result: Quit(),
        ),
        **attributes,
    )


def _assert_clean_rejected_open(
    result,
    *,
    expected_path: Path,
    expected_sha256: str,
    expect_verbose: bool = False,
) -> None:
    from xlvbatools.core.process import is_process_running

    assert result.success is False
    assert result.error is not None
    assert result.attempt_count == 1
    assert result.phase == "workbook_open"
    assert result.diagnostics.dialog_events == ()
    assert result.diagnostics.com_error is not None
    assert isinstance(result.diagnostics.com_error.get("hresult"), int)
    cleanup = result.require_clean_shutdown()
    assert cleanup.is_clean
    assert cleanup.quit_requested is True
    assert cleanup.exited_gracefully is True
    assert cleanup.force_terminated is False
    assert cleanup.still_running is False
    assert cleanup.pid is not None
    assert not is_process_running(cleanup.pid)
    assert result.diagnostics.worker_exit is not None
    assert result.diagnostics.worker_exit.is_clean
    assert _sha256(expected_path) == expected_sha256
    details = cleanup.details
    assert details.get("xlvbatools_version") == __version__
    assert details.get("startup_settle_seconds", 0.0) >= 0.0
    assert details.get("excel_age_at_quit_seconds", 0.0) >= 8.0
    if expect_verbose:
        diag = details.get("shutdown_diagnostics")
        assert isinstance(diag, dict), details
        assert diag["xlvbatools_version"] == __version__
        assert diag["open_failed"] is True
        assert diag["com_refs_after_uninit"].get("interfaces") == 0
        assert diag["com_refs_after_uninit"].get("gateways") == 0
        pre_state = diag["pre_teardown_excel_state"]
        assert pre_state.get("workbooks_count") == 0
        assert "calculation" not in pre_state
        timings = diag["timings"]
        assert timings["excel_startup_seconds"] >= 0.0
        assert timings["workbook_open_seconds"] >= 0.0
        assert timings["startup_settle_seconds"] >= 0.0
        assert timings["excel_age_at_quit_seconds"] >= 8.0
        assert timings["process_age_at_quit_seconds"] == timings["excel_age_at_quit_seconds"]
        assert timings["post_dispatch_age_at_quit_seconds"] >= 6.8
        assert timings["post_open_age_at_quit_seconds"] >= 0.0
        assert timings["quiet_to_quit_seconds"] >= 0.0
        assert timings["exit_wait_seconds"] >= 0.0
        assert timings.get("shutdown_gate_hold_seconds", 0.0) >= 0.0
        assert diag["sentinel"]["workbook_created"] is False
        assert diag["sentinel"]["prepare_started_utc"] is not None
        assert "EXCEL.EXE" in (diag.get("office_module_versions") or {})
        settle = diag.get("startup_settle")
        assert isinstance(settle, dict), diag
        assert settle["time_origin"] == "post_dispatch"
        assert settle["exited_during_settle"] is False
        assert settle["cpu_sampling_available"] is True
        assert isinstance(settle["samples"], list) and len(settle["samples"]) >= 2
    else:
        assert "shutdown_diagnostics" not in details


@pytest.mark.unit
@pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
class TestRejectedOpenShutdownUnit:
    """Deterministic unit coverage for rejected-open settle and diagnostics."""

    def test_rejected_open_min_age_env_parsing(self, monkeypatch):
        from xlvbatools.core._shutdown_diagnostics import rejected_open_min_age_seconds

        monkeypatch.delenv("XLVBA_REJECTED_OPEN_MIN_AGE", raising=False)
        assert rejected_open_min_age_seconds() == pytest.approx(6.8)

        monkeypatch.setenv("XLVBA_REJECTED_OPEN_MIN_AGE", "6.25")
        assert rejected_open_min_age_seconds() == pytest.approx(6.25)

        monkeypatch.setenv("XLVBA_REJECTED_OPEN_MIN_AGE", "0")
        assert rejected_open_min_age_seconds() == 0.0

        monkeypatch.setenv("XLVBA_REJECTED_OPEN_MIN_AGE", "-3")
        assert rejected_open_min_age_seconds() == 0.0

        monkeypatch.setenv("XLVBA_REJECTED_OPEN_MIN_AGE", "not-a-number")
        assert rejected_open_min_age_seconds() == pytest.approx(6.8)

    def test_pre_teardown_state_omits_calculation_when_zero_workbooks(self):
        from xlvbatools.core.session import ExcelSession

        class ZeroWbExcel:
            Workbooks = SimpleNamespace(Count=0)
            CalculationState = 0
            ScreenUpdating = True
            EnableEvents = False
            DisplayAlerts = False
            Interactive = True
            Ready = True

            @property
            def Calculation(self):
                raise AssertionError("Calculation must not be read when Workbooks.Count == 0")

        session = ExcelSession("invalid.xlsm")
        session.excel = ZeroWbExcel()
        state = session._capture_pre_teardown_state()
        assert state["workbooks_count"] == 0
        assert "calculation" not in state
        assert state["calculation_state"] == 0
        assert state["ready"] is True

        # Also guard against CVErr(2042) / #N/A (-2146826246) if a workbook closed mid-probe.
        session.excel = SimpleNamespace(
            Workbooks=SimpleNamespace(Count=1),
            Calculation=-2146826246,
            CalculationState=0,
        )
        state_na = session._capture_pre_teardown_state()
        assert state_na["workbooks_count"] == 1
        assert "calculation" not in state_na

    def test_rejected_open_settles_before_shutdown_gate_and_normal_open_skips_settle(
        self, monkeypatch,
    ):
        from xlvbatools.core import session as session_module

        events: list[str] = []

        class FakeGate:
            def __init__(self):
                self.hold_seconds = None

            def acquire(self, timeout, *, pump=None):
                events.append("gate_acquire")
                return {
                    "acquired": True,
                    "abandoned": False,
                    "timed_out": False,
                    "wait_seconds": 0.001,
                }

            def release(self):
                if self.hold_seconds is None:
                    self.hold_seconds = 0.05
                    events.append("gate_release")

        monkeypatch.setattr(session_module, "ShutdownGate", FakeGate)
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: False)

        # Case 1: rejected open (wb is None) -> must settle BEFORE acquiring ShutdownGate.
        rejected = session_module.ExcelSession("invalid.xlsm", save_on_exit=False)
        rejected.excel_pid = 4242
        rejected._excel_started_monotonic = 10.0
        rejected._open_failed = True
        rejected.excel = _fake_excel(
            Workbooks=SimpleNamespace(Count=0),
            EnableEvents=True,
            DisplayAlerts=True,
            Quit=lambda: events.append("quit"),
        )
        monkeypatch.setattr(
            rejected,
            "_startup_settle_min_age",
            lambda *, had_open_workbook: 8.5 if not had_open_workbook else 0.0,
        )

        def fake_settle(*, min_age, **_kwargs):
            events.append("settle")
            return {
                "min_age_seconds": min_age,
                "settle_seconds": 4.25,
                "excel_age_before_seconds": 3.5,
                "excel_age_after_seconds": 7.75,
                "burst_tail_polls": 1,
                "last_delta_cpu_ms": 0.0,
                "settled_quiet": True,
                "exited_during_settle": False,
            }

        monkeypatch.setattr(rejected, "_settle_startup_before_quit", fake_settle)
        # Force gate path despite mocked is_process_running by bypassing real-fn check.
        monkeypatch.setattr(session_module, "_REAL_IS_PROCESS_RUNNING", session_module.is_process_running)
        monkeypatch.setattr(session_module, "_REAL_TIME", session_module.time)

        rejected.__exit__(RuntimeError, RuntimeError("open failed"), None)
        assert events == ["settle", "gate_acquire", "quit", "gate_release"]
        assert rejected.cleanup_result["details"]["startup_settle_seconds"] == pytest.approx(4.25)

        # Case 2: normal open (wb is not None, already >= 6.5s old) -> must NOT settle.
        events.clear()
        normal = session_module.ExcelSession("valid.xlsm", save_on_exit=False)
        normal.excel_pid = 4243
        normal._excel_started_monotonic = 0.0
        normal.excel = _fake_excel(
            Workbooks=SimpleNamespace(Add=lambda: SimpleNamespace(Saved=True), Count=1),
            EnableEvents=True,
            DisplayAlerts=True,
            Quit=lambda: events.append("quit"),
        )
        normal.wb = SimpleNamespace(Close=lambda save: events.append("close"), Saved=True)
        monkeypatch.setattr(
            normal,
            "_startup_settle_min_age",
            lambda *, had_open_workbook: 0.0 if had_open_workbook else 8.5,
        )
        monkeypatch.setattr(
            normal,
            "_settle_startup_before_quit",
            lambda **kw: pytest.fail("normal session past short-session floor must not settle"),
        )
        normal.__exit__(None, None, None)
        assert events == ["close", "gate_acquire", "quit", "gate_release"]
        assert "startup_settle_seconds" not in normal.cleanup_result["details"]

        # Case 3: verify _startup_settle_min_age measures from _excel_ready_monotonic
        # (post-startup) so slow Excel spawns under CPU load still settle properly.
        clock_now = {"t": 10.0}
        monkeypatch.setattr(
            session_module, "time", SimpleNamespace(monotonic=lambda: clock_now["t"]),
        )
        monkeypatch.setattr(session_module, "_REAL_TIME", session_module.time)
        probe = session_module.ExcelSession("valid.xlsm", save_on_exit=False)
        probe.excel_pid = 4244
        probe.excel = _fake_excel(Quit=lambda: None)
        probe._excel_started_monotonic = 0.0
        probe._excel_ready_monotonic = 3.0  # 7.0s post-startup >= 5.5s
        assert probe._startup_settle_min_age(had_open_workbook=True) == 0.0
        assert probe._startup_settle_min_age(had_open_workbook=False) == pytest.approx(6.8)
        probe._excel_ready_monotonic = 6.0  # 4.0s post-startup < 5.5s (even though total age=10s)
        assert probe._startup_settle_min_age(had_open_workbook=True) == pytest.approx(5.5)

    @pytest.mark.parametrize("raises", [False, True])
    def test_long_macro_checks_for_thread_turnover_after_close(self, monkeypatch, raises):
        from xlvbatools.core import session as session_module

        # The affected session was already 17.7s past DispatchEx. Startup age
        # cannot tell us whether threads are still exiting after Workbook.Close.
        clock = SimpleNamespace(now=17.7)
        fake_time = SimpleNamespace(
            monotonic=lambda: clock.now,
            sleep=lambda dt: setattr(clock, "now", clock.now + dt),
        )
        monkeypatch.setattr(session_module, "time", fake_time)
        monkeypatch.setattr(session_module, "_REAL_TIME", fake_time)
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: True)
        monkeypatch.setattr(session_module, "_REAL_IS_PROCESS_RUNNING", session_module.is_process_running)
        monkeypatch.setattr(session_module, "open_process_sync_handle", lambda pid: None)
        monkeypatch.delenv("XLVBA_REJECTED_OPEN_MIN_AGE", raising=False)
        session = session_module.ExcelSession("macro.xlsm", save_on_exit=False)
        session.excel_pid = 4242
        session._excel_ready_monotonic = 0.0
        session._excel_started_monotonic = -2.5

        def run(name):
            if raises:
                raise RuntimeError("macro failed")
            return False

        session.excel = _fake_excel(Run=run, Quit=lambda: None)
        assert session._startup_settle_min_age(had_open_workbook=True) == 0.0
        assert session.run_macro("Calculate")["success"] is not raises
        floor = session._startup_settle_min_age(had_open_workbook=True)
        assert floor > 0

        # A thread retires and another appears between samples. Count and CPU
        # alone would incorrectly mark both intervals quiet.
        ids = iter([{1, 2}, {1, 2}, {1, 3}])
        monkeypatch.setattr(session_module, "get_pid_thread_ids", lambda pid: next(ids, {1, 3}))
        monkeypatch.setattr(
            session_module, "get_process_times", lambda pid: {"kernel_ms": 0, "user_ms": 0},
        )
        monkeypatch.setattr(session, "_pump_shutdown_messages", lambda: None)
        info = session._settle_startup_before_quit(min_age=floor)
        assert info["settled_quiet"]
        assert info["samples"][1]["thread_count_delta"] == 0
        assert info["samples"][1]["thread_turnover"]
        assert not info["samples"][1]["quiet"]
        assert info["consecutive_quiet_samples"] == 6
        assert info["settle_seconds"] == pytest.approx(2.0)

        quiet = session._settle_startup_before_quit(min_age=floor)
        assert quiet["settled_quiet"]
        assert quiet["settle_seconds"] == pytest.approx(0.5)

    def test_settle_startup_pumps_sta_waits_for_age_floor_and_cpu_burst_tail(self, monkeypatch):
        from xlvbatools.core import session as session_module

        clock = {"now": 3.5}
        pumps = []
        # Simulate exact multi-phase burst with a deceptive single 250ms zero-CPU lull:
        # initial -> burst (+180ms) -> 250ms lull (+0ms) -> burst resumes (+150ms) -> 6 quiet (+10ms each).
        cpu_seq = [
            (200.0, 500.0),  # baseline at monitor_start (7.0s)
            (260.0, 620.0),  # +180ms BURST
            (260.0, 620.0),  # +0ms deceptive single-interval lull (must NOT stop!)
            (310.0, 720.0),  # +150ms BURST RESUMES
            (315.0, 725.0),  # quiet #1
            (320.0, 730.0),  # quiet #2
            (325.0, 735.0),  # quiet #3
            (325.0, 735.0),  # quiet #4
            (325.0, 735.0),  # quiet #5
            (325.0, 735.0),  # quiet #6 -> settled!
        ]
        cpu_iter = iter({"kernel_ms": k, "user_ms": u} for k, u in cpu_seq)

        def fake_sleep(seconds):
            clock["now"] += seconds

        monkeypatch.setattr(
            session_module,
            "time",
            SimpleNamespace(monotonic=lambda: clock["now"], sleep=fake_sleep),
        )
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: True)
        monkeypatch.setattr(
            session_module,
            "get_process_times",
            lambda pid: next(cpu_iter, {"kernel_ms": 325.0, "user_ms": 735.0}),
        )
        monkeypatch.setattr(session_module, "get_pid_thread_ids", lambda pid: frozenset(range(76)))

        session = session_module.ExcelSession("invalid.xlsm")
        session.excel_pid = 9999
        session._excel_started_monotonic = 0.0
        session._excel_ready_monotonic = 0.0
        monkeypatch.setattr(
            session, "_pump_shutdown_messages", lambda: pumps.append(True),
        )

        info = session._settle_startup_before_quit(
            min_age=8.5, max_burst_tail=5.0, quiet_cpu_ms=30.0, sample_interval=0.25,
        )
        assert info["settled_quiet"] is True
        assert info["burst_detected"] is True
        assert info["burst_tail_timed_out"] is False
        assert info["cpu_sampling_available"] is True
        assert info["exited_during_settle"] is False
        assert info["consecutive_quiet_samples"] == 6
        assert info["required_quiet_samples"] == 6
        assert info["burst_tail_polls"] == 9
        assert len(info["samples"]) == 9
        assert info["samples"][1]["quiet"] is True
        assert info["samples"][2]["quiet"] is False
        assert info["seconds_since_last_non_quiet"] >= 1.49
        assert info["excel_age_before_seconds"] == pytest.approx(3.5)
        assert info["excel_age_after_seconds"] >= 9.24
        assert len(pumps) >= 10

    def test_settle_startup_resets_quiet_streak_on_thread_count_change_and_handles_timeout(
        self, monkeypatch,
    ):
        from xlvbatools.core import session as session_module

        clock = {"now": 6.0}
        monkeypatch.setattr(
            session_module,
            "time",
            SimpleNamespace(
                monotonic=lambda: clock["now"],
                sleep=lambda s: clock.__setitem__("now", clock["now"] + s),
            ),
        )
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: True)
        monkeypatch.setattr(
            session_module,
            "get_process_times",
            lambda pid: {"kernel_ms": 100.0, "user_ms": 200.0},  # 0ms CPU delta
        )
        # Thread count changes on sample 2 even though CPU delta is 0ms -> triggers burst_detected.
        tc_iter = iter([74, 74, 76, 76, 76, 76, 76, 76, 76])
        monkeypatch.setattr(
            session_module, "get_pid_thread_ids", lambda pid: frozenset(range(next(tc_iter, 76))),
        )

        session = session_module.ExcelSession("invalid.xlsm")
        session.excel_pid = 9999
        session._excel_started_monotonic = 0.0
        session._excel_ready_monotonic = 0.0
        monkeypatch.setattr(session, "_pump_shutdown_messages", lambda: None)

        info = session._settle_startup_before_quit(
            min_age=6.8, max_burst_tail=4.0, monitor_lead_seconds=0.8,
        )
        assert info["burst_detected"] is True
        assert info["settled_quiet"] is True
        assert info["consecutive_quiet_samples"] == 6
        assert info["samples"][1]["thread_count_delta"] == 2
        assert info["samples"][1]["quiet"] is False

        # Continuous bursts past max_burst_tail must exit cleanly with burst_tail_timed_out=True.
        clock["now"] = 6.8
        cpu_counter = {"v": 0.0}

        def hot_cpu(_pid):
            cpu_counter["v"] += 100.0
            return {"kernel_ms": cpu_counter["v"], "user_ms": 0.0}

        monkeypatch.setattr(session_module, "get_process_times", hot_cpu)
        monkeypatch.setattr(session_module, "get_pid_thread_ids", lambda pid: frozenset(range(76)))
        timed = session._settle_startup_before_quit(
            min_age=6.8, max_burst_tail=0.75, monitor_lead_seconds=0.0,
        )
        assert timed["settled_quiet"] is False
        assert timed["burst_tail_timed_out"] is True
        assert timed["burst_detected"] is True

    def test_settle_startup_exits_early_if_process_terminates(self, monkeypatch):
        from xlvbatools.core import session as session_module

        clock = {"now": 3.5}
        polls = {"n": 0}

        def fake_running(_pid):
            polls["n"] += 1
            return polls["n"] < 3

        monkeypatch.setattr(
            session_module,
            "time",
            SimpleNamespace(
                monotonic=lambda: clock["now"],
                sleep=lambda s: clock.__setitem__("now", clock["now"] + s),
            ),
        )
        monkeypatch.setattr(session_module, "is_process_running", fake_running)

        session = session_module.ExcelSession("invalid.xlsm")
        session.excel_pid = 9999
        session._excel_started_monotonic = 0.0
        monkeypatch.setattr(session, "_pump_shutdown_messages", lambda: None)

        info = session._settle_startup_before_quit(min_age=8.5)
        assert info["exited_during_settle"] is True
        assert info["excel_age_after_seconds"] < 4.5

    def test_shutdown_gate_records_hold_seconds(self, monkeypatch):
        from xlvbatools.core import process
        from unittest.mock import Mock

        kernel = Mock()
        kernel.CreateMutexW.return_value = 55
        kernel.WaitForSingleObject.return_value = 0  # WAIT_OBJECT_0
        monkeypatch.setattr(process, "_get_kernel32", lambda: kernel)
        clock = iter([10.0, 10.0, 10.02, 12.52])
        monkeypatch.setattr(
            process, "time", SimpleNamespace(monotonic=lambda: next(clock, 12.52)),
        )

        gate = process.ShutdownGate("Local\\fake-hold")
        status = gate.acquire(1.0)
        assert status["acquired"] is True
        assert gate.hold_seconds is None
        gate.release()
        assert gate.hold_seconds == pytest.approx(2.5)
        # Releasing twice is idempotent and preserves hold_seconds.
        gate.release()
        assert gate.hold_seconds == pytest.approx(2.5)

    def test_compute_snapshot_delta_reports_cpu_threads_and_windows(self):
        from xlvbatools.core._shutdown_diagnostics import compute_snapshot_delta

        mid = {
            "identity_matches_launch": True,
            "elapsed_seconds": 8.0,
            "process_times": {"kernel_ms": 100.0, "user_ms": 300.0},
            "thread_state": {
                "thread_count": 72,
                "thread_ids": [10, 20, 30],
                "main_thread_stack": ["ntdll!ZwWaitForMultipleObjects", "mso20+0x1"],
                "blocked_thread_stacks": {
                    "20": ["ntdll!NtWaitForSingleObject", "mso30+0x83d33"],
                    "30": ["win32u!Wait"],
                },
            },
            "windows": [{"hwnd": 1, "class_name": "XLMAIN", "visible": False, "title": "Excel"}],
        }
        pre = {
            "identity_matches_launch": True,
            "elapsed_seconds": 20.0,
            "process_times": {"kernel_ms": 250.0, "user_ms": 950.0},
            "thread_state": {
                "thread_count": 76,
                "thread_ids": [10, 20, 40],
                "main_thread_stack": ["ntdll!ZwWaitForMultipleObjects", "mso20+0x1"],
                "blocked_thread_stacks": {
                    "20": ["ntdll!NtWaitForSingleObject", "mso30+0x83d33"],
                    "40": ["shcore!Wait"],
                },
            },
            "windows": [{"hwnd": 1, "class_name": "XLMAIN", "visible": False, "title": "Excel"}],
        }
        delta = compute_snapshot_delta(mid, pre)
        assert delta == {
            "elapsed_delta_seconds": 12.0,
            "kernel_ms_delta": 150.0,
            "user_ms_delta": 650.0,
            "total_cpu_ms_delta": 800.0,
            "thread_count_delta": 4,
            "appeared_tids": [40],
            "disappeared_tids": [30],
            "main_thread_stack_unchanged": True,
            "blocked_thread_stack_changes": {
                "20": "unchanged",
                "30": "disappeared",
                "40": "appeared",
            },
            "windows_unchanged": True,
            "window_count_delta": 0,
        }
        assert compute_snapshot_delta(None, pre) is None
        assert compute_snapshot_delta({**mid, "identity_matches_launch": False}, pre) is None


@pytest.mark.excel
@pytest.mark.skipif(sys.platform != "win32", reason="Windows Excel required")
class TestRejectedOpenShutdownLive:
    """Live Excel regression matrix covering rejected-open failure variants."""

    def test_rejected_open_corrupt_variants_default_and_verbose(
        self, minimal_workbook, tmp_path, monkeypatch,
    ):
        """Plain-text, empty, truncated, invalid-zip, and missing workbooks fail cleanly."""
        # 1. Plain-text invalid XLSM with default diagnostics (run path, matching reproducer).
        monkeypatch.delenv("XLVBA_SHUTDOWN_DIAGNOSTICS", raising=False)
        plain = tmp_path / "invalid_plain.xlsm"
        plain.write_bytes(b"not an Excel workbook")
        plain_sha = _sha256(plain)
        res_plain = Project.open(plain).run("NeverRuns", timeout=60, save=False)
        _assert_clean_rejected_open(
            res_plain, expected_path=plain, expected_sha256=plain_sha, expect_verbose=False,
        )

        # 2. Plain-text invalid XLSM with verbose diagnostics enabled (non-executing path).
        monkeypatch.setenv("XLVBA_SHUTDOWN_DIAGNOSTICS", "1")
        res_verbose = Project.open(plain).list_components(timeout=60)
        _assert_clean_rejected_open(
            res_verbose, expected_path=plain, expected_sha256=plain_sha, expect_verbose=True,
        )
        monkeypatch.delenv("XLVBA_SHUTDOWN_DIAGNOSTICS", raising=False)

        # 3. Empty (0-byte) XLSM.
        empty = tmp_path / "empty.xlsm"
        empty.write_bytes(b"")
        res_empty = Project.open(empty).list_components(timeout=60)
        _assert_clean_rejected_open(
            res_empty, expected_path=empty, expected_sha256=_sha256(empty),
        )

        # 4. Truncated XLSM archive (first 512 bytes of a valid workbook).
        truncated = tmp_path / "truncated.xlsm"
        truncated.write_bytes(Path(minimal_workbook).read_bytes()[:512])
        res_trunc = Project.open(truncated).list_components(timeout=60)
        _assert_clean_rejected_open(
            res_trunc, expected_path=truncated, expected_sha256=_sha256(truncated),
        )

        # 5. Valid ZIP archive with .xlsm extension but invalid workbook contents.
        bad_zip = tmp_path / "bad_zip.xlsm"
        with zipfile.ZipFile(bad_zip, "w") as zf:
            zf.writestr("hello.txt", "not an xlsx package")
        res_zip = Project.open(bad_zip).list_components(timeout=60)
        _assert_clean_rejected_open(
            res_zip, expected_path=bad_zip, expected_sha256=_sha256(bad_zip),
        )

        # 6. Missing workbook path must fail cleanly without spawning Excel.
        missing = tmp_path / "does_not_exist.xlsm"
        res_missing = Project.open(missing).list_components(timeout=60)
        assert res_missing.success is False
        assert res_missing.error is not None
        assert res_missing.diagnostics.cleanup is None or res_missing.diagnostics.cleanup.pid is None

    def test_rejected_open_repeated_paths_and_valid_invalid_transitions(
        self, minimal_workbook, tmp_path,
    ):
        """Repeated same/unique damaged paths and valid<->invalid transitions stay clean."""
        valid = tmp_path / "valid.xlsm"
        shutil.copy2(minimal_workbook, valid)
        damaged_same = tmp_path / "damaged_same.xlsm"
        damaged_same.write_bytes(b"not an Excel workbook")
        damaged_sha = _sha256(damaged_same)

        # Valid -> Invalid transition.
        r_valid_1 = Project.open(valid).list_components(timeout=60)
        r_valid_1.require_success()
        r_valid_1.require_clean_shutdown()

        # Repeated same damaged path (2x).
        for _ in range(2):
            r = Project.open(damaged_same).list_components(timeout=60)
            _assert_clean_rejected_open(
                r, expected_path=damaged_same, expected_sha256=damaged_sha,
            )

        # Repeated unique damaged paths (2x).
        for idx in range(2):
            unique = tmp_path / f"damaged_unique_{idx}.xlsm"
            unique.write_bytes(f"not an Excel workbook #{idx}".encode())
            r = Project.open(unique).list_components(timeout=60)
            _assert_clean_rejected_open(
                r, expected_path=unique, expected_sha256=_sha256(unique),
            )

        # Invalid -> Valid transition.
        r_valid_2 = Project.open(valid).list_components(timeout=60)
        r_valid_2.require_success()
        r_valid_2.require_clean_shutdown()

    def test_rejected_open_three_concurrent_workers_and_unrelated_excel_isolation(
        self, minimal_workbook, tmp_path,
    ):
        """Three concurrent rejected opens stay clean and leave unrelated Excel untouched."""
        from xlvbatools.core.process import is_process_running
        from xlvbatools.core.session import ExcelSession

        unrelated_wb = tmp_path / "unrelated_live.xlsm"
        shutil.copy2(minimal_workbook, unrelated_wb)

        damaged_paths = []
        for idx in range(3):
            p = tmp_path / f"concurrent_bad_{idx}.xlsm"
            p.write_bytes(b"not an Excel workbook")
            damaged_paths.append((p, _sha256(p)))

        with ExcelSession(
            str(unrelated_wb), kill_on_enter=False, save_on_exit=False,
        ) as unrelated:
            unrelated_pid = unrelated.excel_pid
            assert unrelated_pid is not None and is_process_running(unrelated_pid)

            with ThreadPoolExecutor(max_workers=3) as pool:
                futs = [
                    pool.submit(Project.open(p).list_components, timeout=90)
                    for p, _sha in damaged_paths
                ]
                results = [f.result(timeout=180) for f in futs]

            # Unrelated Excel instance must survive completely untouched.
            assert is_process_running(unrelated_pid)
            assert unrelated.wb.Name == "unrelated_live.xlsm"

        assert unrelated.cleanup_result["exited_gracefully"] is True
        assert not is_process_running(unrelated_pid)

        pids = set()
        for (p, sha), res in zip(damaged_paths, results, strict=True):
            _assert_clean_rejected_open(res, expected_path=p, expected_sha256=sha)
            pids.add(res.require_clean_shutdown().pid)
        assert len(pids) == 3

    def test_rejected_open_mixed_with_valid_macro_workflows(
        self, runtime_error_workbook, tmp_path, monkeypatch,
    ):
        """Concurrent valid macro workflows and rejected opens all shut down cleanly."""
        monkeypatch.delenv("XLVBA_REJECTED_OPEN_MIN_AGE", raising=False)
        valid_paths = []
        for idx in range(2):
            p = tmp_path / f"valid_wf_{idx}.xlsm"
            shutil.copy2(runtime_error_workbook, p)
            valid_paths.append(p)

        damaged_paths = []
        for idx in range(2):
            p = tmp_path / f"mixed_bad_{idx}.xlsm"
            p.write_bytes(b"not an Excel workbook")
            damaged_paths.append((p, _sha256(p)))

        def run_valid(path: Path, seed: int):
            res = Project.open(path).workflow(
                [
                    MacroStep(id="stage", macro="HeavyCalculateAndStage", named_ranges={"TestInput": seed}),
                    MacroStep(id="snap", macro="ReadStructuredSnapshot"),
                ],
                timeout=180,
                save=False,
            )
            res.require_success()
            cleanup = res.require_clean_shutdown()
            return cleanup

        with ThreadPoolExecutor(max_workers=4) as pool:
            valid_futs = [
                pool.submit(run_valid, p, i + 1) for i, p in enumerate(valid_paths)
            ]
            bad_futs = [
                pool.submit(Project.open(p).list_components, timeout=90)
                for p, _sha in damaged_paths
            ]
            for fut in valid_futs:
                cleanup = fut.result(timeout=240)
                assert cleanup.is_clean
                assert cleanup.force_terminated is False
                assert cleanup.details["startup_settle_seconds"] > 0
            for (p, sha), fut in zip(damaged_paths, bad_futs, strict=True):
                res = fut.result(timeout=180)
                _assert_clean_rejected_open(res, expected_path=p, expected_sha256=sha)

    def test_rejected_open_targeted_mid_burst_settle_rides_out_active_wave(
        self, tmp_path, monkeypatch,
    ):
        """Setting min_age=4.6s deliberately lands inside Office's Wave 3 burst and exercises multi-poll settling."""
        monkeypatch.setenv("XLVBA_SHUTDOWN_DIAGNOSTICS", "1")
        monkeypatch.setenv("XLVBA_REJECTED_OPEN_MIN_AGE", "4.6")
        bad = tmp_path / "mid_burst_invalid.xlsm"
        bad.write_bytes(b"not an Excel workbook")
        bad_sha = _sha256(bad)

        res = Project.open(bad).run("NeverRuns", timeout=60, save=False)
        assert res.success is False
        assert res.phase == "workbook_open"
        assert res.attempt_count == 1
        assert res.diagnostics.com_error["hresult"] == -2147352567
        cleanup = res.require_clean_shutdown()
        assert cleanup.is_clean
        assert _sha256(bad) == bad_sha
        diag = cleanup.details["shutdown_diagnostics"]
        settle = diag["startup_settle"]
        assert settle["cpu_sampling_available"] is True
        assert settle["burst_detected"] is True
        assert settle["burst_tail_polls"] >= 6
        assert settle["consecutive_quiet_samples"] >= 6
        assert settle["settled_quiet"] is True
        assert len(settle["samples"]) >= 6


@pytest.mark.excel
@pytest.mark.stress
@pytest.mark.skipif(sys.platform != "win32", reason="Windows Excel required")
def test_rejected_open_consecutive_and_parallel_stress(tmp_path):
    """Repeated isolated and 3-worker parallel rejected opens exit cleanly without force kills."""
    profile = os.environ.get("XLVBA_STRESS_PROFILE", "soak").strip().lower()
    isolated_runs = 5 if profile == "release" else 10
    parallel_rounds = 2 if profile == "release" else 4

    damaged = tmp_path / "stress_invalid.xlsm"
    damaged.write_bytes(b"not an Excel workbook")
    damaged_sha = _sha256(damaged)

    for _ in range(isolated_runs):
        res = Project.open(damaged).list_components(timeout=90)
        _assert_clean_rejected_open(res, expected_path=damaged, expected_sha256=damaged_sha)

    for round_idx in range(parallel_rounds):
        round_paths = []
        for worker_idx in range(3):
            p = tmp_path / f"round_{round_idx}_w_{worker_idx}.xlsm"
            p.write_bytes(b"not an Excel workbook")
            round_paths.append((p, _sha256(p)))
        with ThreadPoolExecutor(max_workers=3) as pool:
            futs = [
                pool.submit(Project.open(p).list_components, timeout=90)
                for p, _sha in round_paths
            ]
            for (p, sha), fut in zip(round_paths, futs, strict=True):
                res = fut.result(timeout=180)
                _assert_clean_rejected_open(res, expected_path=p, expected_sha256=sha)
