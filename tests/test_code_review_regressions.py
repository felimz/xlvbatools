"""Unit regression tests covering code review fixes across all subpackages."""

from __future__ import annotations

from contextlib import ExitStack
import json
import logging
from pathlib import Path
from types import SimpleNamespace
import zipfile

import pytest


pytestmark = pytest.mark.unit


def test_platform_error_inherits_from_xlvba_error():
    from xlvbatools._compat import PlatformError
    from xlvbatools.errors import XlvbaError

    assert issubclass(PlatformError, XlvbaError)
    assert issubclass(PlatformError, RuntimeError)


def test_version_info_survives_malformed_direct_url(monkeypatch):
    from importlib import metadata
    from xlvbatools import version as version_module
    from xlvbatools._version import __version__

    class BrokenDist:
        version = __version__

        def read_text(self, name):
            if name == "direct_url.json":
                return "[]"
            return None

    monkeypatch.setattr(metadata, "distribution", lambda _name: BrokenDist())
    info = version_module.get_version_info()
    assert info.version == __version__


def test_publish_tree_replaces_stale_directories_and_accepts_relative_paths(tmp_path, monkeypatch):
    from xlvbatools._files import publish_tree

    monkeypatch.chdir(tmp_path)
    dest = Path("vba_out")
    (dest / "modules").mkdir(parents=True)
    (dest / "modules" / "Deleted.bas").write_text("old", encoding="utf-8")
    (dest / "keep_root.txt").write_text("keep", encoding="utf-8")

    staged = tmp_path / "staging"
    (staged / "modules").mkdir(parents=True)
    (staged / "modules" / "Current.bas").write_text("new", encoding="utf-8")
    previous = tmp_path / "previous"
    previous.mkdir()

    with ExitStack() as rollback:
        publish_tree(staged, dest, previous, rollback, replace_directories=("modules",))
        rollback.pop_all()

    assert not (dest / "modules" / "Deleted.bas").exists()
    assert (dest / "modules" / "Current.bas").read_text(encoding="utf-8") == "new"
    assert (dest / "keep_root.txt").read_text(encoding="utf-8") == "keep"


def test_setup_logging_closes_prior_handlers_and_validates_log_name(tmp_path):
    from xlvbatools.logging import get_latest_log, setup_logging

    with pytest.raises(ValueError):
        setup_logging(log_dir=str(tmp_path), log_name="../escape")

    package_logger = logging.getLogger("xlvbatools")
    try:
        setup_logging(log_dir=str(tmp_path), log_name="first_run")
        first_handlers = [
            h for h in package_logger.handlers if isinstance(h, logging.FileHandler)
        ]
        assert first_handlers

        setup_logging(log_dir=str(tmp_path), log_name="second_run")
        assert package_logger.propagate is False
        for handler in first_handlers:
            assert handler not in package_logger.handlers
            assert handler.stream is None

        latest = get_latest_log(str(tmp_path), log_name="second_run")
        assert latest is not None and Path(latest).name == "second_run.log"
    finally:
        for handler in list(package_logger.handlers):
            package_logger.removeHandler(handler)
            handler.close()


def test_extract_all_clears_stale_deleted_components(tmp_path):
    from xlvbatools.vba import extractor

    output_dir = tmp_path / "vba_src"
    (output_dir / "modules").mkdir(parents=True)
    (output_dir / "modules" / "DeletedMod.bas").write_text("stale", encoding="utf-8")

    class FakeComp:
        Name = "ActiveMod"
        Type = 1

        def Export(self, path):
            Path(path).write_text('Attribute VB_Name = "ActiveMod"\r\n', encoding="utf-8")

    class FakeSession:
        def __init__(self):
            self.vb_project = SimpleNamespace(VBComponents=[FakeComp()])

    manifest = extractor.extract_all("book.xlsm", str(output_dir), _session=FakeSession())
    assert [item["name"] for item in manifest["components"]] == ["ActiveMod"]
    assert not (output_dir / "modules" / "DeletedMod.bas").exists()
    assert (output_dir / "modules" / "ActiveMod.bas").is_file()


def test_inject_all_disables_save_on_failure_and_validates_vb_name(tmp_path, monkeypatch):
    from xlvbatools.vba import injector

    workbook = tmp_path / "book.xlsm"
    workbook.write_bytes(b"placeholder")
    source_dir = tmp_path / "vba_src"
    (source_dir / "modules").mkdir(parents=True)
    (source_dir / "modules" / "modTarget.bas").write_text(
        'Attribute VB_Name = "WrongName"\r\nOption Explicit\r\n',
        encoding="utf-8",
    )

    removed: list[str] = []
    created_sessions: list[object] = []

    class FakeComponents:
        def __init__(self):
            self._items = [SimpleNamespace(Name="modTarget", Type=1)]

        def __iter__(self):
            return iter(self._items)

        def Remove(self, comp):
            removed.append(comp.Name)

        def Import(self, path):
            raise AssertionError("Import must not be called when VB_Name mismatches")

    class FakeSession:
        def __init__(self, *args, **kwargs):
            self.save_on_exit = kwargs.get("save_on_exit", True)
            self.vb_project = SimpleNamespace(VBComponents=FakeComponents())
            created_sessions.append(self)

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

    monkeypatch.setattr(injector, "ExcelSession", FakeSession)
    results = injector.inject_all(
        str(workbook),
        str(source_dir),
        backup=False,
        dry_run=False,
    )
    assert removed == []
    assert results[0]["status"] == "error"
    assert "WrongName" in results[0]["error"]
    assert created_sessions[0].save_on_exit is False


def test_differ_normalizes_comments_dates_numbers_and_operators():
    from xlvbatools.vba.differ import _normalize_vba_line

    tokens_if = _normalize_vba_line("  #If VBA7 Then ' #ticket 123")
    assert ("punctuation", "#") in tokens_if
    assert ("comment", "' #ticket 123") in tokens_if

    tokens_print = _normalize_vba_line("Print #1, a: Print #2, b")
    assert tokens_print.count(("punctuation", "#")) == 2
    assert not any(kind == "date" for kind, _ in tokens_print)

    assert _normalize_vba_line("x = 12") != _normalize_vba_line("x = 1 2")
    assert _normalize_vba_line("If a <= b Then") != _normalize_vba_line("If a < = b Then")
    date_tokens = _normalize_vba_line("d = #01/02/2026#")
    assert ("date", "#01/02/2026#") in date_tokens


def test_dependency_graph_zero_arg_calls_and_property_visibility(tmp_path):
    from xlvbatools.vba.dependency import build_call_graph, render_dot, render_mermaid

    mod_dir = tmp_path / "modules"
    mod_dir.mkdir()
    (mod_dir / "modCalc.bas").write_text(
        'Attribute VB_Name = "modCalc"\n'
        "Option Explicit\n"
        "Public Function Helper() As Long\n"
        "    Helper = 5\n"
        "End Function\n"
        "Public Property Get Rate() As Double\n"
        "    Rate = 0.1\n"
        "End Property\n"
        "Private Property Let Rate(ByVal v As Double)\n"
        "End Property\n"
        "Public Sub Main()\n"
        "    Dim x As Long\n"
        "    x = Helper + 1\n"
        "End Sub\n",
        encoding="utf-8",
    )

    graph = build_call_graph(str(tmp_path))
    assert "modCalc.Helper" in graph.procedures["modCalc.Main"].calls
    rate_proc = graph.procedures["modCalc.Rate"]
    assert rate_proc.access == "Public"
    assert rate_proc.kind == "Property Get"
    assert "graph TD" in render_mermaid(graph)
    assert "digraph" in render_dot(graph)


def test_formatter_handles_static_multiline_if_colons_and_crlf(tmp_path):
    from xlvbatools.vba.formatter import format_file, format_vba

    source = (
        "Public Static Sub Demo()\r\n"
        "If x > 0 And _\r\n"
        "y > 0 Then\r\n"
        "For i = 1 To 3: Debug.Print i: Next i\r\n"
        "End If\r\n"
        "End Sub\r\n"
    )
    formatted = format_vba(source)
    lines = formatted.splitlines()
    assert lines[0] == "Public Static Sub Demo()"
    assert lines[1].startswith("    If x > 0 And _")
    assert lines[3] == "        For i = 1 To 3: Debug.Print i: Next i"
    assert lines[4] == "    End If"
    assert lines[5] == "End Sub"

    target = tmp_path / "Demo.bas"
    target.write_bytes(source.encode("utf-8"))
    summary = format_file(str(target), dry_run=False)
    assert summary["changed"] is True
    assert target.read_text(encoding="utf-8").splitlines() == lines


def test_analysis_rules_regressions():
    from xlvbatools.analysis.rules import (
        check_class_members,
        check_duplicate_declarations,
        check_error_handler,
        check_explicit_access_modifiers,
        check_hardcoded_secrets,
        check_invalid_outside_procedure,
        check_line_continuation,
        check_msgbox,
        check_reserved_keywords,
        check_silent_error_suppression,
        check_undeclared_variables,
    )
    # SM001/SM002 ignore member-chained property access like obj.item.Missing
    caller_lines = [
        "Option Explicit",
        "Public Sub S(ByVal item As clsBox)",
        "    Dim x As Variant",
        "    x = other.item.NonExistent",
        "End Sub",
    ]
    assert check_class_members("m", caller_lines, {"clsbox": {"value"}}) == []

    # RK001 / SD005 handle array return type & comment parens
    rk_lines = [
        "Option Explicit",
        "Public Function GetItems(ByVal x As Long) As Long() ' (note)",
        "End Function",
    ]
    assert check_reserved_keywords("m", rk_lines) == []
    assert check_explicit_access_modifiers("m", rk_lines) == []

    # EH001 rejects On Error GoTo 0 as a handler and flushes at EOF
    eh_lines = [
        "Option Explicit",
        "Public Sub Risky()",
        "    On Error GoTo 0",
        '    Open "a.txt" For Input As #1',
        "End Sub",
    ]
    assert any(issue.rule_id == "EH001" for issue in check_error_handler("m", eh_lines))

    # UV001 catches undeclared ReDim under Option Explicit, while Dim + ReDim is clean
    undeclared_redim = [
        "Option Explicit",
        "Public Sub Work()",
        "    ReDim arr(1 To 5) As Long",
        "    arr(1) = 10",
        "End Sub",
    ]
    assert any(issue.rule_id == "UV001" for issue in check_undeclared_variables("m", undeclared_redim))
    declared_redim = [
        "Option Explicit",
        "Public Sub Work()",
        "    Dim arr() As Long",
        "    ReDim arr(1 To 5)",
        "    arr(1) = 10",
        "End Sub",
    ]
    assert check_undeclared_variables("m", declared_redim) == []
    assert check_duplicate_declarations("m", declared_redim) == []

    # IP001 ignores Global and DefInt
    ip_lines = [
        "Option Explicit",
        "DefInt A-Z",
        "Global g_Count As Long",
    ]
    assert check_invalid_outside_procedure("m", ip_lines) == []

    # PF001 honors multiline UserControl guard
    pf_lines = [
        "Option Explicit",
        "Public Sub Ask()",
        "    If Not Application.UserControl Then",
        "        Exit Sub",
        "    End If",
        '    MsgBox "hi"',
        "End Sub",
    ]
    assert [i for i in check_msgbox("m", pf_lines) if i.rule_id == "PF001"] == []

    # SF001 detects colon-joined On Error Resume Next
    assert any(
        i.rule_id == "SF001"
        for i in check_silent_error_suppression(
            "m", ["Public Sub S()", "    x = 1: On Error Resume Next", "    y = 2", "End Sub"]
        )
    )

    # CL001 does not flag date literals
    assert check_line_continuation("m", ["d = #2026-01-01#"]) == []

    # SC001 does not cross quotes
    assert check_hardcoded_secrets("m", ['Password = "": msg = "hello world"']) == []


def test_lint_fingerprint_ignores_line_shifts_and_disabled_rules_is_case_insensitive():
    from xlvbatools.analysis.filtering import lint_issue_fingerprint
    from xlvbatools.analysis.preflight import lint_project_modules
    from xlvbatools.analysis.project_context import VBAModuleSource
    from xlvbatools.analysis.rules import VBAIssue

    issue_a = VBAIssue("DV001", "ERROR", "m", 10, "Duplicate 'x' previously declared at line 4")
    issue_b = VBAIssue("DV001", "ERROR", "m", 20, "Duplicate 'x' previously declared at line 14")
    assert lint_issue_fingerprint(issue_a) == lint_issue_fingerprint(issue_b)

    module = VBAModuleSource(
        name="m", rel_path="modules/m.bas", module_kind="standard",
        lines=("Public Sub S()", "End Sub"),
    )
    issues, _ = lint_project_modules([module], disabled_rules={"oe001"})
    assert not any(issue.rule_id == "OE001" for issue in issues)


def test_snapshot_prune_validation_zip_slip_and_hash_delimiters(tmp_path):
    from xlvbatools.snapshot.manager import _SnapshotStore, _safe_unpack_zip

    wb = tmp_path / "book.xlsm"
    wb.write_bytes(b"fake")
    vba_dir = tmp_path / "vba"
    vba_dir.mkdir()
    store = _SnapshotStore(str(wb), str(vba_dir), str(tmp_path / "snaps"))
    with pytest.raises(ValueError, match="keep must be at least one"):
        store.prune(keep=0)

    bad_zip = tmp_path / "evil.zip"
    with zipfile.ZipFile(bad_zip, "w") as archive:
        archive.writestr("../escape.bas", "bad")
    with pytest.raises(ValueError, match="unsafe member path"):
        _safe_unpack_zip(bad_zip, tmp_path / "extract")

    dir_a = tmp_path / "a"
    dir_b = tmp_path / "b"
    dir_a.mkdir()
    dir_b.mkdir()
    (dir_a / "x.bas").write_text("a", encoding="utf-8")
    (dir_a / "y.bas").write_text("bc", encoding="utf-8")
    (dir_b / "x.bas").write_text("ab", encoding="utf-8")
    (dir_b / "y.bas").write_text("c", encoding="utf-8")
    assert store._hash_vba_source(str(dir_a)) != store._hash_vba_source(str(dir_b))


def test_watchdog_captures_custom_title_dialog_when_pid_scoped(monkeypatch):
    from xlvbatools.core import watchdog as wd

    handled: list[int] = []

    class FakeUser32:
        def EnumWindows(self, callback, _extra):
            callback(101, 0)
            callback(202, 0)
            return 1

    monkeypatch.setattr(wd, "user32", FakeUser32())
    monkeypatch.setattr(wd, "_is_window_visible", lambda _hwnd: True)
    monkeypatch.setattr(wd, "_get_window_pid", lambda hwnd: (1, 42 if hwnd == 101 else 99))
    monkeypatch.setattr(wd, "_get_window_class", lambda _hwnd: wd.DIALOG_CLASS)
    monkeypatch.setattr(wd, "_get_window_text", lambda _hwnd: "My Custom App Title")

    watcher = wd.DialogWatchdog(target_pid=42, auto_dismiss=False)
    monkeypatch.setattr(watcher, "_handle_dialog", handled.append)
    watcher._scan_for_dialogs()

    assert handled == [101]


def test_workflow_step_failure_preserves_underlying_error_type():
    from xlvbatools.core.workflow import _StepFailure

    err = _StepFailure(
        "boom", phase="macro_execution", code="macro_failed", error_type="ValueError",
    )
    assert err.error_type == "ValueError"


def test_temporarily_unhide_sheet_restores_original_visibility():
    from xlvbatools.workbook.dumper import _temporarily_unhide_sheet

    sheet = SimpleNamespace(Name="Hidden:Sheet/1", Visible=0)
    with _temporarily_unhide_sheet(sheet):
        assert sheet.Visible == -1
    assert sheet.Visible == 0


def test_modifier_disables_save_on_standalone_failure(tmp_path, monkeypatch):
    from xlvbatools.workbook import modifier

    workbook = tmp_path / "book.xlsm"
    workbook.write_bytes(b"placeholder")
    created = []

    class FakeSheet:
        def Range(self, _cell):
            raise RuntimeError("locked cell")

    class FakeSession:
        def __init__(self, *args, **kwargs):
            self.save_on_exit = kwargs.get("save_on_exit", True)
            self.wb = SimpleNamespace(Worksheets=lambda _name: FakeSheet())
            created.append(self)

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

    monkeypatch.setattr(modifier, "ExcelSession", FakeSession)
    assert modifier.modify_cell(str(workbook), "Sheet1", "A1", value=1) is False
    assert created[0].save_on_exit is False


def test_modify_step_validates_2d_range_dimensions():
    from xlvbatools.workflow import ModifyStep

    step = ModifyStep("ok", "Sheet1", {"A1:B2": [[1, 2], [3, 4]]})
    assert step.id == "ok"

    with pytest.raises(ValueError, match="expects shape"):
        ModifyStep("bad-rows", "Sheet1", {"A1:B2": [[1, 2]]})

    with pytest.raises(ValueError, match="expects shape"):
        ModifyStep("bad-cols", "Sheet1", {"A1:B2": [[1, 2, 3], [4, 5, 6]]})


def test_config_loader_rejects_unknown_toml_keys(tmp_path):
    from xlvbatools.config.loader import load_config
    from xlvbatools.errors import ConfigurationError

    cfg = tmp_path / "xlvbatools.toml"
    cfg.write_text('[xlvbatools]\nworkbook = "book.xlsm"\ntypo_key = 1\n', encoding="utf-8")
    with pytest.raises(ConfigurationError, match="Unknown configuration key"):
        load_config(cfg)


def test_cli_regressions_agents_init_modify_snapshot_and_dump(tmp_path, capsys, monkeypatch):
    from xlvbatools.cli import commands
    from xlvbatools.cli.main import main
    from xlvbatools.cli.parser import build_parser

    # Flag inheritance: `xlvba agents --text install`
    parser = build_parser()
    parsed = parser.parse_args(["agents", "--text", "install"])
    assert parsed.output_format == "text"

    # `xlvba snapshot` with no subcommand exits 2 with JSON envelope
    with pytest.raises(SystemExit) as caught:
        main(["snapshot"])
    assert caught.value.code == 2
    payload = json.loads(capsys.readouterr().out)
    assert payload["success"] is False
    assert payload["error"]["code"] == "invalid_arguments"

    # `xlvba init` escapes Windows backslashes and rejects .xlsx
    monkeypatch.chdir(tmp_path)
    with pytest.raises(SystemExit) as caught_xlsx:
        main(["init", "--workbook", "bad.xlsx"])
    assert caught_xlsx.value.code != 0
    capsys.readouterr()

    main(["init", "--workbook", r"sub\my book.xlsm"])
    capsys.readouterr()
    toml_text = (tmp_path / "xlvbatools.toml").read_text(encoding="utf-8")
    assert '"sub/my book.xlsm"' in toml_text

    # Numeric literal regex preserves leading-zero and underscore tokens as strings
    assert not commands._NUMERIC_LITERAL_RE.fullmatch("007")
    assert not commands._NUMERIC_LITERAL_RE.fullmatch("2026_01")
    assert commands._NUMERIC_LITERAL_RE.fullmatch("42")
    assert commands._NUMERIC_LITERAL_RE.fullmatch("-3.14")


def test_workflow_and_macro_open_read_only_when_save_is_false(monkeypatch):
    from xlvbatools.core import workflow
    from xlvbatools.macro import runner

    seen_workflow: list[dict] = []
    seen_macro: list[dict] = []

    class FakeSession:
        def __init__(self, workbook_path, **kwargs):
            self.kwargs = kwargs
            self.excel_pid = 101
            self.phase = "ready"
            self.dialog_events = []
            self.cleanup_result = {
                "pid": 101, "quit_requested": True, "exited_gracefully": True,
                "force_terminated": False, "still_running": False,
            }

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

        def run_macro(self, macro_name, timeout=120):
            return {
                "success": True, "phase": "macro_execution", "macro": macro_name,
                "run_id": "r1", "elapsed_seconds": 0.01, "dialog_events": [],
                "cleanup": self.cleanup_result,
            }

        def save(self):
            pass

    class WorkflowSession(FakeSession):
        def __init__(self, workbook_path, **kwargs):
            super().__init__(workbook_path, **kwargs)
            seen_workflow.append(kwargs)

    class MacroSession(FakeSession):
        def __init__(self, workbook_path, **kwargs):
            super().__init__(workbook_path, **kwargs)
            seen_macro.append(kwargs)

    monkeypatch.setattr(workflow, "ExcelSession", WorkflowSession)
    monkeypatch.setattr(runner, "ExcelSession", MacroSession)

    reporter = SimpleNamespace(
        excel_started=lambda pid: None,
        workflow_step=lambda *args, **kwargs: None,
        phase=lambda phase: None,
    )
    for save_flag in (False, True):
        workflow.execute_workflow(
            {
                "workflow_schema_version": "1.0",
                "workbook_path": "book.xlsm",
                "steps": [{"id": "s1", "kind": "macro", "macro": "Main"}],
                "visible": False,
                "save_on_success": save_flag,
            },
            reporter,
        )
        runner._run_macro_once("book.xlsm", "Main", None, 30, False, save_flag, True, "r1")

    assert [item["read_only"] for item in seen_workflow] == [True, False]
    assert [item["read_only"] for item in seen_macro] == [True, False]


def test_session_teardown_retries_transient_com_busy_and_passes_notify_false(tmp_path, monkeypatch):
    import sys
    if sys.platform != "win32":
        pytest.skip("Windows only")

    import win32com.client
    import win32process
    from xlvbatools.core import session as session_module

    class ComBusyError(Exception):
        def __init__(self, hresult: int):
            super().__init__(hresult, "Call was rejected by callee.", None, None)
            self.hresult = hresult

    open_kwargs: list[dict] = []
    close_attempts = 0
    quit_attempts = 0

    class FakeWorkbook:
        def Close(self, save):
            nonlocal close_attempts
            close_attempts += 1
            if close_attempts == 1:
                raise ComBusyError(-2147418111)

    class FakeDispatch:
        def GetIDsOfNames(self, name):
            return 302

        def Invoke(self, dispid, lcid, flags, result):
            nonlocal quit_attempts
            quit_attempts += 1
            if quit_attempts == 1:
                raise ComBusyError(-2147417846)

    def fake_open(*args, **kwargs):
        open_kwargs.append(kwargs)
        return FakeWorkbook()

    fake_excel = SimpleNamespace(
        _oleobj_=FakeDispatch(),
        Hwnd=99,
        Visible=False,
        DisplayAlerts=False,
        EnableEvents=False,
        AskToUpdateLinks=False,
        AutomationSecurity=3,
        Workbooks=SimpleNamespace(
            Open=fake_open,
            Add=lambda: SimpleNamespace(Saved=False),
        ),
    )

    wb = tmp_path / "book.xlsm"
    wb.touch()
    monkeypatch.setattr(win32com.client, "DispatchEx", lambda _name: fake_excel)
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda _hwnd: (1, 4321))
    monkeypatch.setattr(session_module, "is_process_running", lambda _pid: False)
    monkeypatch.setattr(session_module.ExcelSession, "_pump_shutdown_messages", staticmethod(lambda: None))
    monkeypatch.setattr(session_module.time, "sleep", lambda _seconds: None)

    with session_module.ExcelSession(
        str(wb), enable_watchdog=False, save_on_exit=False, init_delay=0.0, exit_grace_period=2.0,
    ) as session:
        pass

    assert open_kwargs[0]["Notify"] is False
    assert close_attempts == 2
    assert quit_attempts == 2
    assert session.cleanup_result["quit_requested"] is True
    assert session.cleanup_result["exited_gracefully"] is True
    assert "workbook_close_error" not in session.cleanup_result


def test_watchdog_captures_excel_sdm_and_nui_modals_when_pid_scoped(monkeypatch):
    from xlvbatools.core import watchdog as wd

    handled: list[int] = []

    class FakeUser32:
        def EnumWindows(self, callback, _extra):
            callback(101, 0)
            callback(102, 0)
            callback(103, 0)
            return 1

    classes = {101: "bosa_sdm_XL9", 102: "NUIDialog", 103: "XLMAIN"}
    monkeypatch.setattr(wd, "user32", FakeUser32())
    monkeypatch.setattr(wd, "_is_window_visible", lambda _hwnd: True)
    monkeypatch.setattr(wd, "_get_window_pid", lambda _hwnd: (1, 42))
    monkeypatch.setattr(wd, "_get_window_class", lambda hwnd: classes[hwnd])
    monkeypatch.setattr(wd, "_get_window_text", lambda _hwnd: "File in Use")

    watcher = wd.DialogWatchdog(target_pid=42, auto_dismiss=False)
    monkeypatch.setattr(watcher, "_handle_dialog", handled.append)
    watcher._scan_for_dialogs()

    assert handled == [101, 102]
