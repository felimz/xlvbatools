"""Child-process-only builder for disposable live Excel test workbooks."""

from __future__ import annotations

import argparse
import gc
from pathlib import Path
import sys
import time
import traceback


RUNTIME_MODULE = '''Option Explicit
Public Sub CompleteNormally()
    ThisWorkbook.Worksheets(1).Range("A1").Value = 42
End Sub
Public Sub WorkflowRetrieve()
    ThisWorkbook.Worksheets(1).Range("A1").Value = 10
End Sub
Public Sub WorkflowCalculate()
    With ThisWorkbook.Worksheets(1)
        .Range("A3").Value = .Range("A1").Value + .Range("A2").Value
    End With
End Sub
Public Sub WorkflowFail()
    ThisWorkbook.Worksheets(1).Range("A4").Value = 99
    Err.Raise vbObjectError + 102, "WorkflowFail", _
        "Workflow failure."
End Sub
Public Sub WorkflowMustNotRun()
    ThisWorkbook.Worksheets(1).Range("A5").Value = 1
End Sub
Public Sub LeaveScreenUpdatingOff()
    With ThisWorkbook.Worksheets(1)
        .Range("A1").Value = "Visible screenshot content"
        .Range("A2").Value = 123.45
    End With
    Application.ScreenUpdating = False
End Sub
Public Sub VerifyScreenUpdatingStillOff()
    If Application.ScreenUpdating Then
        Err.Raise vbObjectError + 103, "VerifyScreenUpdatingStillOff", _
            "Screenshot capture did not restore ScreenUpdating."
    End If
End Sub
Public Sub VerifyNamedRange()
    If ThisWorkbook.Names("TestInput").RefersToRange.Value <> 42 Then
        Err.Raise vbObjectError + 101, "VerifyNamedRange", _
            "TestInput was not set to 42."
    End If
End Sub
Public Sub ShowMessage()
    MsgBox "Watchdog test message", vbInformation
End Sub
Public Sub ShowFilePicker()
    Dim selected As Variant
    selected = Application.GetOpenFilename()
End Sub
Public Sub LoopForever()
    Do
    Loop
End Sub
Public Sub RaiseMultilineError()
    Err.Raise vbObjectError + 100, "TestMacro", _
        "Diagnostic line one." & vbCrLf & "Diagnostic line two."
End Sub
Public Sub HeavyCalculateAndStage()
    Dim idx As Long
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    For idx = 1 To 40
        ws.Cells(idx, 4).Value = idx * 1.5 + ws.Range("C1").Value
        ws.Cells(idx, 5).Formula = "=D" & CStr(idx) & "*2"
    Next idx
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub
Public Function ReadStructuredSnapshot() As Variant
    Dim snapshot(0 To 39) As Variant
    Dim idx As Long
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    For idx = 0 To 39
        snapshot(idx) = ws.Cells(idx + 1, 5).Value
    Next idx
    ReadStructuredSnapshot = snapshot
End Function
'''

BATCH_FILENAMES: dict[str, str] = {
    "minimal": "minimal.xlsm",
    "runtime": "runtime_error.xlsm",
    "compile_error": "compile_error.xlsm",
    "duplicate_declaration": "duplicate_declaration.xlsm",
    "userform": "userform.xlsm",
    "qualified_lint": "qualified_lint.xlsm",
    "startup_event": "startup_event.xlsm",
    "rich_text": "rich_text.xlsm",
    "date_currency": "date_currency.xlsm",
    "gridlines_true": "gridlines_true.xlsm",
    "gridlines_false": "gridlines_false.xlsm",
}


def _add_module(workbook, name: str, source: str):
    component = workbook.VBProject.VBComponents.Add(1)
    component.Name = name
    code_module = component.CodeModule
    code_module.AddFromString(source.replace("\n", "\r\n"))
    return component, code_module


def _populate_workbook(workbook, kind: str, marker: Path | None) -> None:
    component = None
    code_module = None
    workbook_module = None
    sheet = None
    cell = None
    interior = None
    border = None
    characters = None
    window = None
    label = None
    try:
        if kind in {"runtime", "compile_error", "duplicate_declaration"}:
            component, code_module = _add_module(
                workbook, "modReliabilityTest", RUNTIME_MODULE,
            )
            code_module = None
            component = None
            sheet = workbook.Worksheets(1)
            sheet.Range("C1").Value = 0
            workbook.Names.Add(Name="TestInput", RefersTo=f"={sheet.Name}!$C$1")
            cell = sheet.Range("B1")
            cell.Formula = "=21*2"
            cell.NumberFormat = "0.00"
            interior = cell.Interior
            interior.Color = 65535
            interior = None
            cell = None
            sheet = None

        if kind == "userform":
            component = workbook.VBProject.VBComponents.Add(3)
            component.Name = "ReviewForm"
            label = component.Designer.Controls.Add("Forms.Label.1", "StatusLabel", True)
            label.Caption = "round-trip label"
            label = None
            component = None
            component, code_module = _add_module(
                workbook, "FormCheck",
                "Public Function ReadCaption() As String\n"
                "    ReadCaption = ReviewForm.StatusLabel.Caption\n"
                "    Unload ReviewForm\nEnd Function\n",
            )
        elif kind == "runtime":
            pass
        elif kind == "compile_error":
            component, code_module = _add_module(
                workbook,
                "modCompileFailure",
                "Option Explicit\n"
                "Public Sub CompileFailure()\n"
                "    undeclaredCompileValue = 1\n"
                "End Sub\n",
            )
        elif kind == "duplicate_declaration":
            component, code_module = _add_module(
                workbook,
                "modDuplicateDeclaration",
                "Option Explicit\n"
                "Public Sub DuplicateDeclaration(ByVal FileCount As Long)\n"
                "    Dim FileCount As Long\n"
                "End Sub\n",
            )
        elif kind == "qualified_lint":
            for module in ("FirstModule", "SecondModule"):
                component, code_module = _add_module(
                    workbook, module, "Option Explicit\nPublic Sub SharedName()\nEnd Sub",
                )
                code_module = None
                component = None
            component, code_module = _add_module(workbook, "Caller", (
                "Option Explicit\n"
                "Public Static Sub RunBoth(ParamArray args() As Variant)\n"
                "    FirstModule.SharedName: SecondModule.SharedName\n"
                "End Sub"
            ))
        elif kind == "startup_event":
            workbook_module = workbook.VBProject.VBComponents.Item("ThisWorkbook")
            code_module = workbook_module.CodeModule
            if marker is not None:
                marker_expr = '"' + str(marker).replace('"', '""') + '"'
            else:
                marker_expr = 'ThisWorkbook.Path & "\\workbook_open_ran.txt"'
            code_module.AddFromString((
                "Option Explicit\n"
                "Private Sub Workbook_Open()\n"
                "    Dim channel As Integer\n"
                "    channel = FreeFile\n"
                f"    Open {marker_expr} For Output As #channel\n"
                '    Print #channel, "Workbook_Open executed"\n'
                "    Close #channel\n"
                "End Sub\n"
            ).replace("\n", "\r\n"))
            code_module = None
            workbook_module = None
            component, code_module = _add_module(
                workbook,
                "modStartupSafety",
                "Option Explicit\nPublic Sub SafeProcedure()\nEnd Sub\n",
            )
        elif kind == "rich_text":
            sheet = workbook.Worksheets(1)
            cell = sheet.Range("A1")
            cell.Value = "BoldPlain"
            cell.Font.Bold = False
            cell.Font.Italic = False
            characters = cell.GetCharacters(1, 4)
            characters.Font.Bold = True
            characters = None
            characters = cell.GetCharacters(5, 5)
            characters.Font.Italic = True
            characters = None
            cell = None
            sheet = None
        elif kind == "date_currency":
            sheet = workbook.Worksheets(1)
            cell = sheet.Range("A1")
            cell.Formula = "=DATE(2026,1,2)"
            cell.NumberFormat = "yyyy-mm-dd"
            cell = sheet.Range("B1")
            cell.Value = 12.34
            cell.NumberFormat = "$0.00"
            workbook.Names.Add(Name="DeliveryDate", RefersTo=f"={sheet.Name}!$A$1")
            cell = None
            sheet = None
        elif kind in {"gridlines_true", "gridlines_false"}:
            sheet = workbook.Worksheets(1)
            sheet.Range("A1:D6").RowHeight = 36
            sheet.Range("A1:D6").ColumnWidth = 12
            sheet.Range("A1:D6").Interior.ColorIndex = -4142  # No fill.
            sheet.Range("A1").Value = "Content"
            sheet.Range("A2:B2").Merge()
            sheet.Range("A3:B4").Interior.Color = 40 + 80 * 256 + 120 * 65536
            border = sheet.Range("A5:D5").Borders(9)  # xlEdgeBottom.
            border.LineStyle = 1
            border.Color = 255  # Red cell border must remain visible in off mode.
            border.Weight = 2
            border = None
            window = workbook.Windows(1)
            window.DisplayGridlines = kind == "gridlines_true"
            window = None
            sheet = None
        elif kind != "minimal":
            raise ValueError(f"Unknown workbook fixture kind: {kind}")
    finally:
        label = None
        window = None
        characters = None
        border = None
        interior = None
        cell = None
        sheet = None
        workbook_module = None
        code_module = None
        component = None


def _wait_for_factory_exit(excel_pid: int, timeout: float = 20.0) -> bool:
    from xlvbatools.core.process import (
        close_process_handle,
        is_process_running,
        open_process_sync_handle,
        wait_handle_or_message,
    )
    from xlvbatools.core.session import ExcelSession

    deadline = time.monotonic() + timeout
    handle = open_process_sync_handle(excel_pid)
    pump_messages = True
    try:
        while is_process_running(excel_pid):
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                return not is_process_running(excel_pid)
            if pump_messages:
                try:
                    ExcelSession._pump_shutdown_messages()
                except Exception:
                    pump_messages = False
            slice_seconds = min(0.1, max(0.0, deadline - time.monotonic()))
            if handle is not None:
                if wait_handle_or_message(handle, max(1, int(slice_seconds * 1000))) == 0:
                    return True
            else:
                time.sleep(slice_seconds)
        return True
    finally:
        if handle is not None:
            close_process_handle(handle)


def _build_many(specs: list[tuple[str, Path, Path | None]]) -> None:
    import pythoncom
    import win32com.client
    import win32process

    from xlvbatools.core.process import is_process_running, kill_process_by_pid

    excel = None
    workbook = None
    sentinel = None
    quit_dispatch = None
    excel_pid = None
    com_initialized = False
    pythoncom.CoInitialize()
    com_initialized = True
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        _, excel_pid = win32process.GetWindowThreadProcessId(excel.Hwnd)
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        # Keep one lightweight sentinel workbook open across the batch so
        # closing each saved template never tears down Excel's automation server.
        sentinel = excel.Workbooks.Add()
        sentinel.Saved = True

        for kind, output, marker in specs:
            output.parent.mkdir(parents=True, exist_ok=True)
            workbook = excel.Workbooks.Add()
            _populate_workbook(workbook, kind, marker)
            gc.collect()
            workbook.SaveAs(str(output), FileFormat=52)
            workbook.Close(False)
            workbook = None
            gc.collect()
    finally:
        if workbook is not None:
            try:
                workbook.Close(False)
            except Exception:
                pass
        workbook = None
        if excel is not None:
            try:
                excel.EnableEvents = False
                excel.DisplayAlerts = False
                if sentinel is None:
                    sentinel = excel.Workbooks.Add()
                sentinel.Saved = True
            except Exception:
                sentinel = None
            try:
                quit_dispatch = excel._oleobj_
                quit_dispid = quit_dispatch.GetIDsOfNames("Quit")
                excel = None
                sentinel = None
                gc.collect()
                gc.collect()
                quit_dispatch.Invoke(quit_dispid, 0, 1, 0)
            except Exception:
                pass
            finally:
                sentinel = None
                excel = None
                quit_dispatch = None
                gc.collect()
        sentinel = None
        excel = None
        quit_dispatch = None
        gc.collect()
        if com_initialized:
            try:
                pythoncom.CoFreeUnusedLibraries()
            finally:
                pythoncom.CoUninitialize()
        if excel_pid is not None:
            if not _wait_for_factory_exit(excel_pid, timeout=20.0):
                kill_process_by_pid(excel_pid)
                _wait_for_factory_exit(excel_pid, timeout=10.0)
            if is_process_running(excel_pid):
                raise RuntimeError(f"Fixture Excel PID {excel_pid} did not exit")


def _build(kind: str, output: Path, marker: Path | None) -> None:
    _build_many([(kind, output, marker)])


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--kind",
        choices=tuple(BATCH_FILENAMES),
    )
    parser.add_argument("--output", type=Path)
    parser.add_argument("--marker", type=Path)
    parser.add_argument(
        "--batch-dir",
        type=Path,
        help="build multiple static template workbooks inside one Excel process",
    )
    parser.add_argument(
        "--kinds",
        help="comma-separated subset of kinds for --batch-dir (default: all)",
    )
    args = parser.parse_args()

    if args.batch_dir is not None:
        if args.kind is not None or args.output is not None:
            parser.error("--batch-dir cannot be combined with --kind or --output")
        batch_dir = args.batch_dir.resolve()
        if args.kinds:
            kinds = [item.strip() for item in args.kinds.split(",") if item.strip()]
            unknown = [item for item in kinds if item not in BATCH_FILENAMES]
            if unknown:
                parser.error(f"Unknown workbook fixture kinds: {', '.join(unknown)}")
        else:
            kinds = list(BATCH_FILENAMES)
        specs = [
            (kind, batch_dir / BATCH_FILENAMES[kind], None)
            for kind in kinds
            if not (batch_dir / BATCH_FILENAMES[kind]).is_file()
        ]
        try:
            if specs:
                _build_many(specs)
        except Exception:
            traceback.print_exc()
            return 1
        print(f"WORKBOOK_FIXTURE_BATCH_READY={batch_dir}", flush=True)
        return 0

    if args.kind is None or args.output is None:
        parser.error("either --batch-dir or both --kind and --output are required")
    try:
        _build(args.kind, args.output.resolve(), args.marker)
    except Exception:
        traceback.print_exc()
        return 1
    print(f"WORKBOOK_FIXTURE_READY={args.output.resolve()}", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
