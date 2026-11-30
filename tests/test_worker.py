"""Contract tests for the shared isolated Excel worker protocol."""

import json
import os
from types import SimpleNamespace

import pytest


@pytest.mark.unit
def test_macro_worker_payload_keeps_operation_data_inside_envelope(monkeypatch):
    from xlvbatools.core.worker_entry import _dispatch
    from xlvbatools.macro import runner

    monkeypatch.setattr(
        runner,
        "_run_macro_once",
        lambda **kwargs: {
            "success": True,
            "phase": "complete",
            "run_id": "run-123",
            "return_value": 42,
            "dialog_events": [],
            "cleanup": {"still_running": False},
        },
    )
    reporter = SimpleNamespace(
        phase=lambda value: None,
        excel_started=lambda pid: None,
    )

    result = _dispatch("run_macro", {}, reporter)

    assert result["data"] == {"run_id": "run-123", "return_value": 42}
    assert "run_id" not in result
    assert "return_value" not in result


@pytest.mark.integration
def test_file_protocol_runs_offline_dry_run_in_separate_interpreter(tmp_path):
    from xlvbatools.core.worker import (
        WORKER_PROTOCOL_VERSION,
        execute_worker_request,
    )

    source = tmp_path / "vba_source"
    source.mkdir()
    (source / "manifest.json").write_text(
        json.dumps({
            "components": [{
                "name": "modExample",
                "type_code": 1,
                "type_name": "standard_module",
                "file": "modules/modExample.bas",
                "line_count": 3,
                "sha256": "abc",
            }],
        }),
        encoding="utf-8",
    )

    (source / "modules").mkdir()
    (source / "modules/modExample.bas").write_text("Option Explicit\n", encoding="utf-8")

    result = execute_worker_request(
        "inject",
        {
            "workbook_path": str(tmp_path / "not-opened.xlsm"),
            "source_dir": str(source),
            "component": None,
            "backup": False,
            "dry_run": True,
            "backup_limit": 5,
        },
        timeout=15,
    )

    assert result["success"] is True, result
    assert result["protocol_version"] == WORKER_PROTOCOL_VERSION
    assert result["request_id"]
    assert result["worker_pid"] != os.getpid()
    assert result["worker_pid"] == result["executor_pid"]
    assert result["worker_exit"] == {
        "pid": result["worker_pid"],
        "exit_code": 0,
        "exited": True,
        "reaped": True,
        "force_terminated": False,
        "still_running": False,
    }
    assert result["excel_pid"] is None
    assert result["cleanup"] == {}
    assert result["data"][0]["status"] == "dry-run"


@pytest.mark.integration
def test_worker_setup_failure_is_structured(tmp_path):
    from xlvbatools.core.worker import execute_worker_request

    result = execute_worker_request(
        "extract", {"workbook_path": str(tmp_path / "missing.xlsm")},
        timeout=15,
    )

    assert result["success"] is False
    assert result["operation"] == "extract"
    assert result["worker_pid"] != os.getpid()
    assert result["primary_error"]
    assert result["cleanup"]["pid"] is None
    assert result["cleanup"]["still_running"] is False


@pytest.mark.unit
def test_worker_transport_executes_exactly_one_attempt(monkeypatch):
    from xlvbatools.core import worker

    calls = []

    def fake_once(operation, arguments, *, timeout):
        calls.append((operation, arguments, timeout))
        return {
            "success": False,
            "primary_error": "(-2147023174, 'The RPC server is unavailable.')",
            "cleanup": {"still_running": False},
        }

    monkeypatch.setattr(worker, "_execute_worker_request_once", fake_once)
    result = worker.execute_worker_request(
        "modify", {"workbook_path": "book.xlsm"}, timeout=9,
    )

    assert result["success"] is False
    assert len(calls) == 1


@pytest.mark.unit
def test_worker_wraps_only_process_creation_failure(monkeypatch):
    from xlvbatools.core import worker

    def fail_creation(*args, **kwargs):
        raise OSError("CreateProcess failed")

    monkeypatch.setattr(worker.subprocess, "Popen", fail_creation)

    with pytest.raises(worker.WorkerCreationError, match="CreateProcess failed"):
        worker.execute_worker_request("extract", {}, timeout=1)


@pytest.mark.unit
def test_session_start_is_published_before_excel_session_construction(monkeypatch):
    from xlvbatools.core import session, worker_entry

    phases = []

    class SentinelError(RuntimeError):
        pass

    class FakeExcelSession:
        def __init__(self, *args, **kwargs):
            assert phases == ["session_start"]
            raise SentinelError("stop before COM")

    monkeypatch.setattr(session, "ExcelSession", FakeExcelSession)
    reporter = SimpleNamespace(phase=phases.append, excel_started=lambda pid: None)

    with pytest.raises(SentinelError, match="stop before COM"):
        worker_entry._session_result(
            "list_components",
            {"workbook_path": "book.xlsm"},
            reporter,
        )

    assert phases == ["session_start"]


@pytest.mark.unit
def test_worker_mode_injection_raises_before_partial_save(tmp_path, monkeypatch):
    from xlvbatools.vba import injector

    source = tmp_path / "vba_source"
    source.mkdir()
    (source / "manifest.json").write_text(
        json.dumps({
            "components": [{
                "name": "modBroken",
                "type_code": 1,
                "type_name": "standard_module",
                "file": "modules/modBroken.bas",
            }],
        }),
        encoding="utf-8",
    )
    (source / "modules").mkdir()
    (source / "modules" / "modBroken.bas").write_text(
        "Option Explicit\n", encoding="utf-8",
    )
    monkeypatch.setattr(
        injector, "_inject_single",
        lambda *args, **kwargs: (_ for _ in ()).throw(RuntimeError("broken import")),
    )

    with pytest.raises(RuntimeError, match="modBroken: broken import"):
        injector.inject_all(
            str(tmp_path / "book.xlsm"),
            str(source),
            backup=False,
            _session=SimpleNamespace(vb_project=object()),
            _raise_on_error=True,
        )


@pytest.mark.unit
def test_abrupt_worker_exit_reads_final_ownership_before_deciding_to_retry(monkeypatch):
    from pathlib import Path
    from xlvbatools.core import worker

    def exited_process(argv, **kwargs):
        Path(argv[-1]).write_text(json.dumps({"phase": "workbook_open", "excel_pid": 7654}))
        return SimpleNamespace(pid=9876, returncode=1, poll=lambda: 1, wait=lambda **_: 1)

    monkeypatch.setattr(worker.subprocess, "Popen", exited_process)
    monkeypatch.setattr(worker, "is_process_running", lambda pid: False)
    result = worker.execute_worker_request("run_macro", {})
    assert result["phase"] == "workbook_open"
    assert result["cleanup"]["pid"] == 7654
    assert "worker_start_failed" not in str(result)


@pytest.mark.unit
@pytest.mark.parametrize("timeout", [float("nan"), float("inf"), float("-inf")])
def test_nonfinite_timeout_rejected_before_dispatch(timeout):
    from xlvbatools import Operation, OperationRequest
    from xlvbatools.core.worker import execute_worker_request

    with pytest.raises(ValueError, match="finite"):
        OperationRequest(Operation.INSPECT, timeout=timeout)
    with pytest.raises(ValueError, match="finite"):
        execute_worker_request("inspect", {}, timeout=timeout)


@pytest.mark.unit
def test_worker_serializes_excel_dates_and_currency(tmp_path):
    from datetime import datetime
    from decimal import Decimal
    from xlvbatools.core.worker_entry import _atomic_json

    target = tmp_path / "result.json"
    _atomic_json(str(target), {"cells": [datetime(2026, 1, 2, 12, 30), Decimal("12.3456")]})
    assert json.loads(target.read_text())["cells"] == ["2026-01-02 12:30:00", "12.3456"]


@pytest.mark.unit
def test_macro_values_release_unsupported_objects_and_preserve_nested_arrays():
    from datetime import date
    from decimal import Decimal
    from xlvbatools.core.session import _macro_value

    assert _macro_value(((1, "x"), (date(2026, 1, 2), Decimal("2.50")))) == [
        [1, "x"], ["2026-01-02", "2.50"],
    ]
    with pytest.raises(TypeError, match="object"):
        _macro_value(object())


@pytest.mark.unit
def test_timeout_observes_pid_published_during_worker_shutdown(monkeypatch):
    from pathlib import Path
    from xlvbatools.core import worker

    owned = []

    class Process:
        pid = 4321
        returncode = None

        def __init__(self, argv, **kwargs):
            self.progress = Path(argv[-1])

        def poll(self):
            return self.returncode

        def wait(self, timeout=None):
            return self.returncode

    def terminate(process, pid):
        owned.append(pid)
        process.progress.write_text(json.dumps({"phase": "workbook_open", "excel_pid": 7654}))
        process.returncode = 1
        return {"pid": pid, "worker_terminated": pid is None, "still_running": False}

    monkeypatch.setattr(worker.subprocess, "Popen", Process)
    monkeypatch.setattr(worker, "_terminate_owned_processes", terminate)
    result = worker.execute_worker_request("inspect", {}, timeout=1e-9)
    assert owned == [None, 7654]
    assert result["timed_out"] and result["cleanup"]["worker_terminated"]
    assert result["cleanup"]["pid"] == result["excel_pid"] == 7654
