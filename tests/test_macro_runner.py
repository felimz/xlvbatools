"""Unit tests for structured macro orchestration."""

import json

import pytest


@pytest.mark.unit
def test_strict_setup_failure_does_not_run_macro(monkeypatch):
    from xlvbatools.macro import runner

    calls = []

    class FakeSession:
        def __init__(self, *args, **kwargs):
            self.phase = "ready"
            self.cleanup_result = {"still_running": False}
            self.dialog_events = []

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

        def set_named_range(self, name, value, strict=False):
            assert strict is True
            raise KeyError(name)

        def run_macro(self, macro_name, timeout=120):
            calls.append(macro_name)

    monkeypatch.setattr(runner, "ExcelSession", FakeSession)
    result = runner._run_macro_once(
        "book.xlsm", "NeverRuns", {"Missing": 1}, 10, False, True, True, "run-1"
    )

    assert result["success"] is False
    assert result["phase"] == "named_range_setup"
    assert result["macro"] == "NeverRuns"
    assert calls == []


@pytest.mark.unit
def test_timeout_requires_positive_value():
    from xlvbatools.macro.runner import run_macro
    with pytest.raises(ValueError, match="greater than zero"):
        run_macro("book.xlsm", "Macro", timeout=0)


@pytest.mark.excel
@pytest.mark.parametrize(
    "trials", [1, pytest.param(10, marks=pytest.mark.stress)], ids=["single", "repeated"],
)
def test_open_error_releases_dispatch_proxies_before_quit(tmp_path, trials):
    import os

    from xlvbatools import Project
    from xlvbatools.core.process import is_process_running

    profile = os.environ.get("XLVBA_STRESS_PROFILE", "soak").strip().lower()
    effective_trials = 5 if trials > 1 and profile == "release" else trials

    workbook = tmp_path / "invalid.xlsm"
    workbook.write_bytes(b"not an Excel workbook")
    for trial in range(1, effective_trials + 1):
        result = Project.open(workbook).run("NeverRuns", save=False, timeout=60)
        print(json.dumps({"trial": trial, "result": result.to_dict()}), flush=True)
        assert not result.success
        assert result.phase == "workbook_open"
        assert result.attempt_count == 1
        assert result.diagnostics.com_error["hresult"] == -2147352567  # DISP_E_EXCEPTION
        assert result.error is not None and workbook.name in result.error.message
        assert not result.diagnostics.dialog_events
        worker = result.diagnostics.worker_exit
        assert worker is not None and worker.is_clean
        assert not is_process_running(worker.pid)
        cleanup = result.require_clean_shutdown()
        assert cleanup.pid == result.diagnostics.excel_pid
        assert not is_process_running(cleanup.pid)
        assert cleanup.details["grace_period_seconds"] == 20
        assert 0 <= cleanup.details["exit_wait_seconds"] <= cleanup.details["shutdown_seconds"]


@pytest.mark.unit
def test_macro_attempt_reports_session_time_and_dialogs_from_teardown(monkeypatch):
    from types import SimpleNamespace
    from xlvbatools.macro import runner

    class Session:
        excel_pid = 123

        def __init__(self, *args, **kwargs):
            self.cleanup_result = {}
            self.dialog_events = []

        def __enter__(self):
            return self

        def run_macro(self, name, timeout):
            return {"success": True, "elapsed_seconds": 0.01, "dialog_events": []}

        def __exit__(self, *args):
            self.dialog_events.append(SimpleNamespace(to_dict=lambda: {"sequence": 1}))

    ticks = iter([10.0, 16.0])
    monkeypatch.setattr(runner, "time", SimpleNamespace(monotonic=lambda: next(ticks)))
    monkeypatch.setattr(runner, "ExcelSession", Session)
    result = runner._run_macro_once("test.xlsm", "Run", None, 60, False, False, True, "id")
    assert result["elapsed_seconds"] == 6.0
    assert result["macro_elapsed_seconds"] == 0.01
    assert result["dialog_events"] == [{"sequence": 1}]


@pytest.mark.unit
def test_targeted_timeout_cleanup(monkeypatch):
    from xlvbatools.core import worker

    killed = []

    class Process:
        returncode = None

        def wait(self, timeout):
            if self.returncode is None:
                raise worker.subprocess.TimeoutExpired("worker", timeout)

        def poll(self):
            return self.returncode

        def terminate(self):
            self.returncode = -15

        def kill(self):
            self.returncode = -9

    states = iter([True, False])
    monkeypatch.setattr(worker, "is_process_running", lambda pid: next(states, False))
    monkeypatch.setattr(worker, "kill_process_by_pid", lambda pid: killed.append(pid) or True)
    cleanup = worker._terminate_owned_processes(Process(), 4321, grace_period=0)

    assert killed == [4321]
    assert cleanup["pid"] == 4321
    assert cleanup["force_terminated"] is True
    assert cleanup["worker_terminated"] is True
    assert cleanup["still_running"] is False


@pytest.mark.excel
def test_worker_returns_multiline_runtime_error(runtime_error_workbook):
    from xlvbatools.macro.runner import run_macro

    result = run_macro(runtime_error_workbook, "RaiseMultilineError", timeout=20, save_on_exit=False)
    assert result["success"] is False
    assert result["phase"] == "macro_execution"
    assert "Diagnostic line one." in result["primary_error"]
    assert "Diagnostic line two." in result["primary_error"]
    assert result["cleanup"]["still_running"] is False


@pytest.mark.excel
@pytest.mark.parametrize("macro_name", ["ShowMessage", "ShowFilePicker"])
def test_worker_dismisses_modal_ui(runtime_error_workbook, macro_name):
    from xlvbatools.macro.runner import run_macro

    result = run_macro(runtime_error_workbook, macro_name, timeout=20, save_on_exit=False)
    assert result.get("timed_out", False) is False
    assert result["success"] is True
    assert result["dialog_events"]
    assert result["dialog_events"][0]["dismissed"] is True
    assert result["cleanup"]["still_running"] is False


@pytest.mark.excel
def test_timeout_preserves_unrelated_excel(
    runtime_error_workbook, minimal_workbook,
):
    from xlvbatools.core.process import is_process_running
    from xlvbatools.core.session import ExcelSession
    from xlvbatools.macro.runner import run_macro

    # Manage the unrelated instance through the same ownership contract. Raw
    # test-created COM proxies retained after Application.Quit can emit native
    # pywin32 finalizer diagnostics even when the product cleanup is correct.
    with ExcelSession(
        minimal_workbook,
        save_on_exit=False,
        kill_on_enter=False,
        read_only=True,
    ) as unrelated_session:
        unrelated_pid = unrelated_session.excel_pid
        result = run_macro(runtime_error_workbook, "LoopForever", timeout=6, save_on_exit=False)
        assert result["timed_out"] is True
        assert result["excel_pid"] != unrelated_pid
        assert is_process_running(unrelated_pid)
        assert unrelated_session.wb.Name

    assert unrelated_session.cleanup_result["still_running"] is False


@pytest.mark.unit
def test_macro_open_failure_keeps_owned_session_cleanup(monkeypatch):
    from xlvbatools.macro import runner

    class FailedOpen:
        def __init__(self, *args, **kwargs):
            self.phase = "workbook_open"
            self.excel_pid = 1234
            self.dialog_events = []
            self.cleanup_result = {"pid": 1234, "exited_gracefully": True}

        def __enter__(self):
            raise RuntimeError("cannot open workbook")

        def __exit__(self, *args):
            pass

    monkeypatch.setattr(runner, "ExcelSession", FailedOpen)
    result = runner._run_macro_once("book.xlsm", "Main", None, 10, False, False, True, "id")
    assert result["phase"] == "workbook_open"
    assert result["cleanup"] == {"pid": 1234, "exited_gracefully": True}
