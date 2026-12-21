"""Regression tests for parallel Excel shutdown coordination and diagnostics."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import gc
import os
from pathlib import Path
import shutil
import sys
import threading
import time
from types import SimpleNamespace
from unittest.mock import Mock
import uuid
import weakref

import pytest

from xlvbatools import CleanupReport, MacroStep, Project
from xlvbatools._version import __version__


def _fake_excel(*, Quit, **attributes):
    return SimpleNamespace(
        _oleobj_=SimpleNamespace(
            GetIDsOfNames=lambda name: 302,
            Invoke=lambda dispid, lcid, flags, result: Quit(),
        ),
        **attributes,
    )


@pytest.mark.unit
@pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
class TestShutdownGateUnit:
    """Unit coverage for the per-user Win32 ShutdownGate coordination mutex."""

    @pytest.mark.parametrize("macro", [True, False], ids=["macro", "rejected-open"])
    @pytest.mark.parametrize("cpu,threads,burst", [
        (0.0, {1, 2}, False),
        (296.875, {1, 2}, True),
        (0.0, {1, 3}, True),
    ])
    def test_gate_wait_rechecks_activity_within_deadline(
        self, monkeypatch, macro, cpu, threads, burst,
    ):
        from xlvbatools.core import session as mod

        clock = SimpleNamespace(now=10.0)
        monkeypatch.setattr(mod, "time", SimpleNamespace(monotonic=lambda: clock.now))
        session = mod.ExcelSession("valid.xlsm")
        session.excel_pid = 123
        session._macro_invoked = macro
        session._open_failed = not macro
        session._last_activity = (0.0, frozenset({1, 2}))
        monkeypatch.setattr(mod, "get_process_times", lambda pid: {"kernel_ms": 0, "user_ms": cpu})
        monkeypatch.setattr(mod, "get_pid_thread_ids", lambda pid: frozenset(threads))
        pump_messages = Mock()
        monkeypatch.setattr(session, "_pump_shutdown_messages", pump_messages)
        settle = Mock(return_value={"settled_quiet": True, "settle_seconds": 1.5})
        monkeypatch.setattr(session, "_settle_startup_before_quit", settle)

        def acquire(timeout, *, pump):
            assert timeout == 15.0
            clock.now += 0.1
            pump()
            settle.assert_not_called()
            clock.now = 23.0  # two seconds remain in the original gate wait
            pump()
            return {"acquired": True}

        status = session._acquire_shutdown_gate(SimpleNamespace(acquire=acquire), 15.0)
        assert pump_messages.call_count == 2
        assert status["acquired"]
        if burst:
            settle.assert_called_once_with(min_age=0.0, max_burst_tail=2.0, min_quiet_samples=6)
            assert status["activity_rechecks"][0]["settled_quiet"]
        else:
            settle.assert_not_called()
            assert "activity_rechecks" not in status

    def test_shutdown_gate_acquires_and_releases_real_mutex(self):
        from xlvbatools.core.process import ShutdownGate

        gate = ShutdownGate(f"Local\\xlvbatools-test-gate-{uuid.uuid4().hex}")
        status = gate.acquire(1.0)
        try:
            assert status["acquired"] is True
            assert status["abandoned"] is False
            assert status["timed_out"] is False
            assert status["wait_seconds"] >= 0.0
        finally:
            gate.release()

    def test_shutdown_gate_serializes_concurrent_threads(self):
        from xlvbatools.core.process import ShutdownGate

        mutex_name = f"Local\\xlvbatools-test-serial-{uuid.uuid4().hex}"
        gate1 = ShutdownGate(mutex_name)
        gate2 = ShutdownGate(mutex_name)
        events: list[str] = []
        entered_first = threading.Event()
        status2: dict[str, object] = {}

        def holder():
            s = gate1.acquire(2.0)
            assert s["acquired"] is True
            events.append("holder_acquired")
            entered_first.set()
            time.sleep(0.25)
            events.append("holder_releasing")
            gate1.release()

        def waiter():
            assert entered_first.wait(timeout=2.0)
            status2.update(gate2.acquire(2.0))
            events.append("waiter_acquired")
            gate2.release()

        t1 = threading.Thread(target=holder)
        t2 = threading.Thread(target=waiter)
        t1.start()
        t2.start()
        t1.join(timeout=5.0)
        t2.join(timeout=5.0)

        assert status2.get("acquired") is True
        assert float(status2.get("wait_seconds", 0.0)) >= 0.15
        assert events == ["holder_acquired", "holder_releasing", "waiter_acquired"]

    def test_shutdown_gate_handles_abandoned_mutex(self, monkeypatch):
        from xlvbatools.core import process

        kernel = Mock()
        kernel.CreateMutexW.return_value = 99
        kernel.WaitForSingleObject.return_value = 0x80  # WAIT_ABANDONED_0
        monkeypatch.setattr(process, "_get_kernel32", lambda: kernel)

        gate = process.ShutdownGate("Local\\fake-abandoned")
        status = gate.acquire(1.0)
        gate.release()

        assert status["acquired"] is True
        assert status["abandoned"] is True
        assert status["timed_out"] is False
        kernel.ReleaseMutex.assert_called_once_with(99)
        kernel.CloseHandle.assert_called_once_with(99)

    def test_shutdown_gate_timeout_returns_without_deadlock(self, monkeypatch):
        from xlvbatools.core import process

        kernel = Mock()
        kernel.CreateMutexW.return_value = 77
        kernel.WaitForSingleObject.return_value = 0x102  # WAIT_TIMEOUT
        monkeypatch.setattr(process, "_get_kernel32", lambda: kernel)
        clock = iter([0.0, 0.0, 0.25, 0.25])
        monkeypatch.setattr(
            process, "time", SimpleNamespace(monotonic=lambda: next(clock, 0.25)),
        )

        gate = process.ShutdownGate("Local\\fake-timeout")
        status = gate.acquire(0.2)
        gate.release()

        assert status["acquired"] is False
        assert status["timed_out"] is True
        kernel.ReleaseMutex.assert_not_called()
        kernel.CloseHandle.assert_called_once_with(77)

    def test_shutdown_gate_pumps_messages_while_waiting_and_respects_deadline(self, monkeypatch):
        from xlvbatools.core import process

        kernel = Mock()
        kernel.CreateMutexW.return_value = 88
        monkeypatch.setattr(process, "_get_kernel32", lambda: kernel)
        wait_results = iter([1, 1, 0])
        monkeypatch.setattr(
            process, "wait_handle_or_message", lambda handle, ms: next(wait_results, 0),
        )
        pumps = []

        gate = process.ShutdownGate("Local\\fake-pump")
        status = gate.acquire(1.0, pump=lambda: pumps.append(True))
        gate.release()

        assert status["acquired"] is True
        assert len(pumps) == 2
        kernel.ReleaseMutex.assert_called_once_with(88)
        kernel.CloseHandle.assert_called_once_with(88)


@pytest.mark.unit
@pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
class TestShutdownDiagnosticsUnit:
    """Unit coverage for failure-triggered & opt-in shutdown diagnostics."""

    def test_shutdown_env_toggles(self, monkeypatch):
        from xlvbatools.core._shutdown_diagnostics import (
            shutdown_diagnostics_enabled,
            shutdown_serialization_enabled,
        )

        monkeypatch.delenv("XLVBA_SHUTDOWN_DIAGNOSTICS", raising=False)
        monkeypatch.delenv("XLVBA_SHUTDOWN_SERIALIZE", raising=False)
        assert shutdown_diagnostics_enabled() is False
        assert shutdown_serialization_enabled() is True

        monkeypatch.setenv("XLVBA_SHUTDOWN_DIAGNOSTICS", "1")
        monkeypatch.setenv("XLVBA_SHUTDOWN_SERIALIZE", "0")
        assert shutdown_diagnostics_enabled() is True
        assert shutdown_serialization_enabled() is False

    def test_process_snapshot_verifies_identity_and_guards_pid_reuse(self):
        from xlvbatools.core._shutdown_diagnostics import (
            collect_process_snapshot,
            get_process_times,
        )

        pid = os.getpid()
        times = get_process_times(pid)
        assert times is not None
        assert times["creation_filetime"] > 0
        assert times["creation_utc"] is not None

        matching = collect_process_snapshot(
            pid,
            expected_creation_filetime=times["creation_filetime"],
            include_wct=False,
        )
        assert matching["identity_matches_launch"] is True
        assert "windows" in matching
        assert matching["thread_state"]["thread_count"] >= 1

        mismatched = collect_process_snapshot(
            pid,
            expected_creation_filetime=times["creation_filetime"] + 1,
            include_wct=False,
        )
        assert mismatched["identity_matches_launch"] is False
        assert "windows" not in mismatched
        assert "thread_state" not in mismatched

    def test_session_omits_verbose_diagnostics_on_fast_clean_exit(self, monkeypatch):
        from xlvbatools.core import session as session_module

        monkeypatch.delenv("XLVBA_SHUTDOWN_DIAGNOSTICS", raising=False)
        session = session_module.ExcelSession("dummy.xlsm", save_on_exit=False)
        session.excel_pid = 4242
        session.excel = _fake_excel(
            Workbooks=SimpleNamespace(Add=lambda: SimpleNamespace(Saved=False), Count=1),
            Calculation=-4105,
            CalculationState=0,
            ScreenUpdating=True,
            EnableEvents=True,
            DisplayAlerts=False,
            Interactive=True,
            Ready=True,
            Quit=lambda: None,
        )
        session.wb = SimpleNamespace(Close=lambda save: None, Saved=True, ReadOnly=True)
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: False)

        session.__exit__(None, None, None)

        details = session.cleanup_result["details"]
        assert details["xlvbatools_version"] == __version__
        assert "shutdown_diagnostics" not in details

    def test_session_attaches_diagnostics_when_opt_in_env_set(self, monkeypatch):
        from xlvbatools.core import session as session_module

        monkeypatch.setenv("XLVBA_SHUTDOWN_DIAGNOSTICS", "1")
        session = session_module.ExcelSession("dummy.xlsm", save_on_exit=False)
        session.excel_pid = 4242
        session.excel = _fake_excel(
            Workbooks=SimpleNamespace(Add=lambda: SimpleNamespace(Saved=False), Count=1),
            Calculation=-4105,
            CalculationState=0,
            ScreenUpdating=True,
            EnableEvents=True,
            DisplayAlerts=False,
            Interactive=True,
            Ready=True,
            Quit=lambda: None,
        )
        session.wb = SimpleNamespace(Close=lambda save: None, Saved=False, ReadOnly=True)
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: False)

        session.__exit__(None, None, None)

        diag = session.cleanup_result["details"]["shutdown_diagnostics"]
        assert diag["xlvbatools_version"] == __version__
        assert diag["excel_pid"] == 4242
        assert diag["pre_teardown_excel_state"] == {
            "calculation": -4105,
            "calculation_state": 0,
            "screen_updating": True,
            "enable_events": True,
            "display_alerts": False,
            "interactive": True,
            "ready": True,
            "workbooks_count": 1,
            "wb_saved": False,
            "wb_read_only": True,
        }
        assert "quit_call_seconds" in diag["timings"]
        assert "exit_wait_seconds" in diag["timings"]

    def test_session_attaches_diagnostics_and_retry_history_on_busy_and_unclean_exit(
        self, monkeypatch,
    ):
        from xlvbatools.core import session as session_module

        monkeypatch.delenv("XLVBA_SHUTDOWN_DIAGNOSTICS", raising=False)
        busy_calls = {"close": 0}

        class BusyError(RuntimeError):
            hresult = -2147418111  # RPC_E_CALL_REJECTED

        def flaky_close(_save):
            busy_calls["close"] += 1
            if busy_calls["close"] == 1:
                raise BusyError("call rejected")

        session = session_module.ExcelSession(
            "dummy.xlsm", save_on_exit=False, exit_grace_period=1.0,
        )
        session.excel_pid = 4242
        session.excel = _fake_excel(
            Workbooks=SimpleNamespace(Add=lambda: SimpleNamespace(Saved=True), Count=1),
            Quit=lambda: None,
        )
        session.wb = SimpleNamespace(Close=flaky_close, Saved=True, ReadOnly=True)

        killed = []
        clock = {"now": 0.0}

        def fake_sleep(seconds):
            clock["now"] += seconds

        monkeypatch.setattr(
            session_module,
            "time",
            SimpleNamespace(monotonic=lambda: clock["now"], sleep=fake_sleep),
        )
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: not killed)
        monkeypatch.setattr(
            session_module, "kill_process_by_pid", lambda pid: killed.append(pid) or True,
        )

        session.__exit__(None, None, None)

        assert killed == [4242]
        assert session.cleanup_result["force_terminated"] is True
        retries = session.cleanup_result["details"]["teardown_retries"]
        assert len(retries) == 1
        assert retries[0]["step"] == "workbook_close"
        assert retries[0]["attempts"] == 2
        assert retries[0]["hresults"] == [-2147418111]
        assert retries[0]["succeeded"] is True
        diag = session.cleanup_result["details"]["shutdown_diagnostics"]
        assert diag["teardown_retries"] == retries

    def test_session_diagnostics_retain_zero_com_proxies(self, monkeypatch):
        from xlvbatools.core import session as session_module

        monkeypatch.setenv("XLVBA_SHUTDOWN_DIAGNOSTICS", "1")
        dispatch = SimpleNamespace(GetIDsOfNames=lambda name: 302, Invoke=lambda *a: None)

        class FakeExcel:
            _oleobj_ = dispatch
            Calculation = -4105
            CalculationState = 0
            ScreenUpdating = True
            EnableEvents = True
            DisplayAlerts = False
            Interactive = True
            Ready = True
            Workbooks = SimpleNamespace(Add=lambda: SimpleNamespace(Saved=True), Count=1)

        class FakeWb:
            Saved = True
            ReadOnly = True

            def Close(self, _save):
                return None

        session = session_module.ExcelSession("dummy.xlsm", save_on_exit=False)
        session.excel_pid = 4242
        session.excel = FakeExcel()
        session.wb = FakeWb()
        excel_ref = weakref.ref(session.excel)
        wb_ref = weakref.ref(session.wb)
        monkeypatch.setattr(session_module, "is_process_running", lambda pid: False)

        session.__exit__(None, None, None)
        gc.collect()
        gc.collect()

        assert excel_ref() is None
        assert wb_ref() is None
        assert "shutdown_diagnostics" in session.cleanup_result["details"]

    def test_worker_tempdir_cleanup_error_does_not_discard_result(self, monkeypatch):
        from xlvbatools.core import worker

        captured_kwargs: dict[str, object] = {}
        real_td = worker.tempfile.TemporaryDirectory

        def spy_td(*args, **kwargs):
            captured_kwargs.update(kwargs)
            return real_td(*args, **kwargs)

        monkeypatch.setattr(worker.tempfile, "TemporaryDirectory", spy_td)
        # Exercise a fast invalid-request error path to reach TemporaryDirectory creation.
        with pytest.raises(ValueError):
            worker.execute_worker_request("", {}, timeout=1.0)
        # Verify the source passes ignore_cleanup_errors=True so AV/scanner locks
        # on progress.json never discard a completed operation's result.
        source = Path(worker.__file__).read_text(encoding="utf-8")
        assert "ignore_cleanup_errors=True" in source


def _run_two_step_snapshot_workflow(workbook_path: Path, seed: int) -> dict[str, object]:
    steps = [
        MacroStep(
            id="stage",
            macro="HeavyCalculateAndStage",
            named_ranges={"TestInput": seed},
        ),
        MacroStep(
            id="snapshot",
            macro="ReadStructuredSnapshot",
        ),
    ]
    result = Project.open(workbook_path).workflow(steps, timeout=180, save=False)
    workflow = result.require_success()
    cleanup = result.require_clean_shutdown()
    assert workflow is not None
    returned = workflow.step("snapshot").data.details["return_value"]
    return {
        "returned": returned,
        "pid": cleanup.pid,
        "cleanup": cleanup,
        "result": result,
    }


@pytest.mark.excel
@pytest.mark.skipif(sys.platform != "win32", reason="Windows Excel required")
class TestParallelShutdownLive:
    """Live synthetic Excel regressions covering Section 9 concurrency scenarios."""

    def test_parallel_separate_copies_identical_basename_two_step_snapshot(
        self, runtime_error_workbook, tmp_path,
    ):
        """3 concurrent workers opening separate copies named qualification.xlsm."""
        from xlvbatools.core.process import is_process_running

        copies: list[tuple[Path, int]] = []
        for idx in range(3):
            sub = tmp_path / f"worker_{idx}"
            sub.mkdir()
            copy_path = sub / "qualification.xlsm"
            shutil.copy2(runtime_error_workbook, copy_path)
            copies.append((copy_path, (idx + 1) * 10))

        with ThreadPoolExecutor(max_workers=3) as pool:
            futures = [
                pool.submit(_run_two_step_snapshot_workflow, path, seed)
                for path, seed in copies
            ]
            outcomes = [fut.result(timeout=240) for fut in futures]

        pids = set()
        for (path, seed), outcome in zip(copies, outcomes, strict=True):
            returned = outcome["returned"]
            assert isinstance(returned, (list, tuple)) and len(returned) == 40
            assert returned[0] == pytest.approx((1.5 + seed) * 2.0)
            assert returned[39] == pytest.approx((40 * 1.5 + seed) * 2.0)
            cleanup = outcome["cleanup"]
            assert cleanup.is_clean
            assert cleanup.force_terminated is False
            assert cleanup.pid is not None
            assert not is_process_running(cleanup.pid)
            pids.add(cleanup.pid)
        assert len(pids) == 3

    def test_parallel_unique_basenames_and_shared_workbook_concurrent_workflows(
        self, runtime_error_workbook, tmp_path,
    ):
        """Concurrent unique basenames plus 3-worker shared-workbook read-only workflows."""
        from xlvbatools.core.process import is_process_running

        unique_paths = []
        for idx in range(3):
            p = tmp_path / f"unique_model_{idx}.xlsm"
            shutil.copy2(runtime_error_workbook, p)
            unique_paths.append(p)

        shared_path = tmp_path / "shared_model.xlsm"
        shutil.copy2(runtime_error_workbook, shared_path)

        with ThreadPoolExecutor(max_workers=3) as pool:
            unique_futs = [
                pool.submit(_run_two_step_snapshot_workflow, p, i + 1)
                for i, p in enumerate(unique_paths)
            ]
            unique_out = [f.result(timeout=240) for f in unique_futs]

            shared_futs = [
                pool.submit(_run_two_step_snapshot_workflow, shared_path, i + 5)
                for i in range(3)
            ]
            shared_out = [f.result(timeout=240) for f in shared_futs]

        for outcome in unique_out + shared_out:
            cleanup = outcome["cleanup"]
            assert cleanup.is_clean
            assert cleanup.force_terminated is False
            assert not is_process_running(cleanup.pid)

    def test_parallel_mixed_saving_failing_compile_modal_and_unrelated_excel(
        self, runtime_error_workbook, compile_error_workbook, minimal_workbook, tmp_path,
    ):
        """Mixed concurrent saving, failed macro, corrupt open, compile modal, and unrelated Excel."""
        from xlvbatools.core.process import is_process_running
        from xlvbatools.core.session import ExcelSession

        unrelated_wb = tmp_path / "unrelated_keep_open.xlsm"
        shutil.copy2(minimal_workbook, unrelated_wb)

        save_wb = tmp_path / "saving_copy.xlsm"
        shutil.copy2(runtime_error_workbook, save_wb)

        fail_macro_wb = tmp_path / "failing_macro.xlsm"
        shutil.copy2(runtime_error_workbook, fail_macro_wb)

        corrupt_wb = tmp_path / "corrupt.xlsm"
        corrupt_wb.write_bytes(b"not an Excel workbook")

        compile_wb = tmp_path / "compile_err.xlsm"
        shutil.copy2(compile_error_workbook, compile_wb)

        def run_save():
            res = Project.open(save_wb).workflow(
                [MacroStep(id="ok", macro="CompleteNormally")],
                timeout=180,
                save=True,
            )
            res.require_success()
            return res.require_clean_shutdown()

        def run_fail_macro():
            res = Project.open(fail_macro_wb).workflow(
                [MacroStep(id="boom", macro="WorkflowFail")],
                timeout=180,
                save=False,
            )
            assert res.success is False
            return res.require_clean_shutdown()

        def run_corrupt_open():
            res = Project.open(corrupt_wb).run("CompleteNormally", timeout=120, save=False)
            assert res.success is False
            return res.require_clean_shutdown()

        def run_compile_modal():
            res = Project.open(compile_wb).lint_workbook(compile_test=True, timeout=180)
            assert res.success is False
            return res.require_clean_shutdown()

        with ExcelSession(
            str(unrelated_wb), kill_on_enter=False, save_on_exit=False,
        ) as unrelated:
            unrelated_pid = unrelated.excel_pid
            assert unrelated_pid is not None and is_process_running(unrelated_pid)

            with ThreadPoolExecutor(max_workers=4) as pool:
                futs = [
                    pool.submit(run_save),
                    pool.submit(run_fail_macro),
                    pool.submit(run_corrupt_open),
                    pool.submit(run_compile_modal),
                ]
                cleanups = [f.result(timeout=240) for f in futs]

            # Unrelated Excel instance must survive untouched.
            assert is_process_running(unrelated_pid)
            assert unrelated.wb.Name == "unrelated_keep_open.xlsm"

        assert unrelated.cleanup_result["exited_gracefully"] is True
        assert not is_process_running(unrelated_pid)
        for cleanup in cleanups:
            assert cleanup.is_clean
            assert cleanup.force_terminated is False
            assert not is_process_running(cleanup.pid)

    def test_opt_in_shutdown_diagnostics_in_live_worker(
        self, runtime_error_workbook, tmp_path, monkeypatch,
    ):
        """XLVBA_SHUTDOWN_DIAGNOSTICS=1 populates full provenance and timings."""
        monkeypatch.setenv("XLVBA_SHUTDOWN_DIAGNOSTICS", "1")
        wb_copy = tmp_path / "qualification.xlsm"
        shutil.copy2(runtime_error_workbook, wb_copy)

        result = Project.open(wb_copy).workflow(
            [
                MacroStep(id="stage", macro="HeavyCalculateAndStage", named_ranges={"TestInput": 7}),
                MacroStep(id="snap", macro="ReadStructuredSnapshot"),
            ],
            timeout=180,
            save=False,
        )
        result.require_success()
        cleanup = result.require_clean_shutdown()
        diag = cleanup.details.get("shutdown_diagnostics")
        assert isinstance(diag, dict), cleanup.details
        assert diag["xlvbatools_version"] == __version__
        assert diag["request_id"] == result.request_id
        assert diag["worker_pid"] == result.diagnostics.worker_pid
        assert diag["excel_pid"] == cleanup.pid
        assert diag["excel_creation_utc"]
        assert diag["worker_creation_utc"]
        assert diag["worker_exit_utc"]
        assert diag["com_refs_after_uninit"].get("interfaces") == 0
        assert diag["pre_teardown_excel_state"].get("wb_read_only") is True
        assert diag["timings"]["exit_wait_seconds"] >= 0.0


@pytest.mark.excel
@pytest.mark.stress
@pytest.mark.skipif(sys.platform != "win32", reason="Windows Excel required")
def test_consecutive_parallel_identical_basename_waves_and_simultaneous_quit(
    runtime_error_workbook, tmp_path,
):
    """Consecutive 3-worker waves plus simultaneous-Quit barrier stay clean."""
    from xlvbatools.core.process import is_process_running
    from xlvbatools.core.session import ExcelSession

    profile = os.environ.get("XLVBA_STRESS_PROFILE", "soak").strip().lower()
    normal_waves = 3 if profile == "release" else 6
    barrier_waves = 1 if profile == "release" else 2

    for wave in range(normal_waves):
        paths = []
        for idx in range(3):
            sub = tmp_path / f"wave_{wave}_{idx}"
            sub.mkdir()
            p = sub / "qualification.xlsm"
            shutil.copy2(runtime_error_workbook, p)
            paths.append(p)
        with ThreadPoolExecutor(max_workers=3) as pool:
            futs = [
                pool.submit(_run_two_step_snapshot_workflow, p, wave * 10 + i)
                for i, p in enumerate(paths)
            ]
            for fut in futs:
                out = fut.result(timeout=240)
                assert out["cleanup"].is_clean
                assert not is_process_running(out["cleanup"].pid)

    # Simultaneous Quit barrier waves exercising ShutdownGate coordination directly.
    for bwave in range(barrier_waves):
        barrier = threading.Barrier(3)
        paths = []
        for idx in range(3):
            sub = tmp_path / f"barrier_{bwave}_{idx}"
            sub.mkdir()
            p = sub / "qualification.xlsm"
            shutil.copy2(runtime_error_workbook, p)
            paths.append(p)

        def run_barrier_session(wb_path: Path) -> CleanupReport:
            sess = ExcelSession(
                str(wb_path),
                visible=False,
                save_on_exit=False,
                kill_on_enter=False,
                read_only=True,
                allow_workbook_events=True,
                allow_macro_execution=True,
            )
            with sess:
                sess.set_named_range("TestInput", 3, strict=True)
                r1 = sess.run_macro("HeavyCalculateAndStage")
                r2 = sess.run_macro("ReadStructuredSnapshot")
                assert r1["success"] and r2["success"]
                barrier.wait(timeout=120)
            return CleanupReport.from_mapping(sess.cleanup_result)

        with ThreadPoolExecutor(max_workers=3) as pool:
            futs = [pool.submit(run_barrier_session, p) for p in paths]
            for fut in futs:
                cleanup = fut.result(timeout=240)
                assert cleanup.is_clean, cleanup
                assert cleanup.force_terminated is False, cleanup
                assert cleanup.pid is not None and not is_process_running(cleanup.pid)
