"""
Tests for xlvbatools.analysis.rules -- VBA static analysis rules.
"""

import pytest
from xlvbatools.analysis.rules import (
    check_dim_after_exec,
    check_const_after_exec,
    check_line_continuation,
    check_unbalanced_blocks,
    check_msgbox,
    check_implicit_variant,
    check_active_refs,
    check_option_explicit,
    check_undeclared_variables,
    check_duplicate_declarations,
    check_block_declarations,
    check_one_declaration_per_line,
    check_avoid_integer,
    check_explicit_param_passing,
    check_explicit_access_modifiers,
    check_line_length,
    check_no_call_keyword,
    check_hardcoded_secrets,
    check_absolute_paths,
    check_type_suffixes,
    check_fragile_selection,
    check_silent_error_suppression,
    check_error_handler,
    check_filedialog_guard,
    check_unused_local_variables,
    check_empty_procedures,
    check_consecutive_blank_lines,
    check_double_spacing,
    check_reserved_keywords,
    check_invalid_outside_procedure,
    check_class_members,
    run_all_rules,
    _is_entry_point,
)


@pytest.mark.unit
class TestDimAfterExec:
    """DS001: Dim statement after executable code."""

    def test_dim_at_top_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim x As Double\n",
            "    Dim y As Long\n",
            "    x = 42\n",
            "End Sub\n",
        ]
        issues = check_dim_after_exec("test.bas", lines)
        assert len(issues) == 0

    def test_dim_after_exec_fails(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim x As Double\n",
            "    x = 42\n",
            "    Dim y As Long\n",
            "End Sub\n",
        ]
        issues = check_dim_after_exec("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "DS001"
        assert issues[0].severity == "WARNING"
        assert issues[0].line_num == 4

    def test_dim_in_separate_procs_passes(self):
        lines = [
            "Public Sub A()\n",
            "    Dim x As Double\n",
            "    x = 1\n",
            "End Sub\n",
            "Public Sub B()\n",
            "    Dim y As Long\n",
            "    y = 2\n",
            "End Sub\n",
        ]
        issues = check_dim_after_exec("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestLineContinuation:
    """LC001: Orphaned line continuation."""

    def test_correct_continuation_passes(self):
        lines = [
            "    x = a + b _\n",
            "        + c\n",
        ]
        issues = check_line_continuation("test.bas", lines)
        assert len(issues) == 0

    def test_orphaned_continuation_warns(self):
        lines = [
            "    x = SomeFunc_\n",
        ]
        issues = check_line_continuation("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "LC001"
        assert issues[0].severity == "WARNING"


@pytest.mark.unit
class TestUnbalancedBlocks:
    """SB001: Unbalanced Sub/Function blocks."""

    def test_balanced_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Debug.Print 1\n",
            "End Sub\n",
        ]
        issues = check_unbalanced_blocks("test.bas", lines)
        assert len(issues) == 0

    def test_missing_end_sub_fails(self):
        lines = [
            "Public Sub Test()\n",
            "    Debug.Print 1\n",
        ]
        issues = check_unbalanced_blocks("test.bas", lines)
        assert len(issues) == 1
        assert "lacks a corresponding 'End Sub'" in issues[0].message

    def test_extra_end_sub_fails(self):
        lines = [
            "End Sub\n",
        ]
        issues = check_unbalanced_blocks("test.bas", lines)
        assert len(issues) == 1
        assert "without a matching start statement" in issues[0].message

    def test_nested_function_balanced(self):
        lines = [
            "Public Sub Outer()\n",
            "End Sub\n",
            "Public Function Inner() As Long\n",
            "    Inner = 42\n",
            "End Function\n",
        ]
        issues = check_unbalanced_blocks("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestMsgBox:
    """PF001: MsgBox detection."""

    def test_msgbox_warns(self):
        lines = [
            "Public Sub Test()\n",
            '    MsgBox "Hello"\n',
            "End Sub\n",
        ]
        issues = check_msgbox("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "PF001"

    def test_commented_msgbox_passes(self):
        lines = [
            "'    MsgBox \"Hello\"\n",
        ]
        issues = check_msgbox("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestImplicitVariant:
    """PF002: Dim without explicit type."""

    def test_explicit_type_passes(self):
        lines = ["    Dim x As Double\n"]
        issues = check_implicit_variant("test.bas", lines)
        assert len(issues) == 0

    def test_implicit_variant_warns(self):
        lines = ["    Dim x\n"]
        issues = check_implicit_variant("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "PF002"


@pytest.mark.unit
class TestActiveRefs:
    """PF003: ActiveSheet/ActiveCell usage."""

    def test_activesheet_warns(self):
        lines = ["    ActiveSheet.Range(\"A1\").Value = 1\n"]
        issues = check_active_refs("test.bas", lines)
        assert len(issues) == 1
        assert "ActiveSheet" in issues[0].message

    def test_explicit_ref_passes(self):
        lines = ["    ws.Range(\"A1\").Value = 1\n"]
        issues = check_active_refs("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestOptionExplicit:
    """OE001: Missing Option Explicit."""

    def test_with_option_explicit_passes(self):
        lines = [
            "Option Explicit\n",
            "Dim x As Long\n",
        ]
        issues = check_option_explicit("test.bas", lines)
        assert len(issues) == 0

    def test_missing_option_explicit_warns(self):
        lines = [
            "Dim x As Long\n",
            "Public Sub Test()\n",
            "End Sub\n",
        ]
        issues = check_option_explicit("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "OE001"
        assert issues[0].severity == "ERROR"


@pytest.mark.unit
class TestBlockDeclarations:
    """BK001: Local variable declaration inside control-flow blocks."""

    def test_block_declarations_warns(self):
        lines = [
            "Public Sub Test()\n",
            "    If True Then\n",
            "        Dim x As Long\n",
            "    End If\n",
            "End Sub\n",
        ]
        issues = check_block_declarations("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "BK001"
        assert issues[0].severity == "WARNING"
        assert "inside a 'If' block" in issues[0].message

    def test_block_declarations_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim x As Long\n",
            "    If True Then\n",
            "        x = 5\n",
            "    End If\n",
            "End Sub\n",
        ]
        issues = check_block_declarations("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestLinterStyleGuideRules:
    """Test cases for the newly introduced style guide rules."""

    def test_one_declaration_per_line(self):
        # Commas inside dim are forbidden
        lines = ["    Dim a, b As Long\n"]
        issues = check_one_declaration_per_line("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD002"
        assert issues[0].severity == "STYLE"

        # Safe for single var or array parens
        lines = ["    Dim arr(1 to 5, 1 to 2) As Long\n"]
        issues = check_one_declaration_per_line("test.bas", lines)
        assert len(issues) == 0

    def test_avoid_integer(self):
        lines = ["    Dim count As Integer\n"]
        issues = check_avoid_integer("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "PF004"
        assert issues[0].severity == "WARNING"

        lines = ["    Dim count As Long\n"]
        issues = check_avoid_integer("test.bas", lines)
        assert len(issues) == 0

    def test_explicit_param_passing(self):
        lines = ["Public Sub Run(x As Long, ByVal y As Double)\n"]
        issues = check_explicit_param_passing("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD005"
        assert "Argument 'x' does not specify ByVal or ByRef" in issues[0].message

        # Test Optional parameters
        lines = ["Public Sub Run(Optional cnt As Long, ParamArray args() As Variant)\n"]
        issues = check_explicit_param_passing("test.bas", lines)
        assert len(issues) == 1
        assert "Argument 'cnt' does not specify" in issues[0].message

        lines = ["Public Sub Run(ByRef x As Long, ByVal y As Double)\n"]
        issues = check_explicit_param_passing("test.bas", lines)
        assert len(issues) == 0

    def test_explicit_access_modifiers(self):
        # Procedure missing modifier
        lines = [
            "Sub Calculate()\n",
            "End Sub\n",
        ]
        issues = check_explicit_access_modifiers("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD006"

        # Module-level variable missing modifier (bare Dim)
        lines = [
            "Dim moduleVar As Long\n",
            "Public Sub Test()\n",
            "End Sub\n",
        ]
        issues = check_explicit_access_modifiers("test.bas", lines)
        assert len(issues) == 1
        assert "Module-level variable declaration lacks" in issues[0].message

    def test_line_length(self):
        lines = ["    " + "x" * 120 + "\n"]
        issues = check_line_length("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD010"

    def test_no_call_keyword(self):
        lines = ["    Call SaveFile(filepath)\n"]
        issues = check_no_call_keyword("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD014"


@pytest.mark.unit
class TestRunAllRules:
    """Test the rule orchestrator."""

    def test_all_rules_run(self):
        lines = [
            "Dim x\n",
            "Public Sub Test()\n",
            '    MsgBox "hi"\n',
            "    ActiveSheet.Range(\"A1\").Value = 1\n",
            "End Sub\n",
        ]
        issues = run_all_rules("test.bas", lines)
        rule_ids = {i.rule_id for i in issues}
        assert "OE001" in rule_ids  # Missing Option Explicit
        assert "PF001" in rule_ids  # MsgBox
        assert "PF002" in rule_ids  # Implicit Variant
        assert "PF003" in rule_ids  # ActiveSheet

    def test_disabled_rules_skipped(self):
        lines = [
            "Dim x\n",
            "Public Sub Test()\n",
            '    MsgBox "hi"\n',
            "End Sub\n",
        ]
        issues = run_all_rules("test.bas", lines, disabled_rules=["PF001", "PF002"])
        rule_ids = {i.rule_id for i in issues}
        assert "PF001" not in rule_ids
        assert "PF002" not in rule_ids


@pytest.mark.unit
class TestAdvancedLinterRules:
    """Test cases for the newly introduced advanced security and dead code rules."""

    def test_hardcoded_secrets(self):
        lines = [
            "Dim pass As String\n",
            'pass = "secret123"\n',
            'apiKey = "AB125"\n',
            '\' Hardcoded password in comment should be ignored: pass = "secret123"\n',
            'x = 1 \' inline comment: pwd = "xyz"\n',
        ]
        issues = check_hardcoded_secrets("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SC001"
        assert issues[0].severity == "WARNING"

    def test_absolute_paths(self):
        lines = [
            'Dim path As String\n',
            'path = "C:\\Users\\felim\\Documents\\file.txt"\n',
            '\' Commented path: "C:\\Users\\felim\\Documents\\file.txt"\n',
            'y = 2 \' inline: "C:\\Users\\felim\\file.txt"\n',
        ]
        issues = check_absolute_paths("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SC002"
        assert issues[0].severity == "WARNING"

    def test_type_suffixes(self):
        lines = [
            "Dim count%\n",
            "Dim name$\n",
            "' Comment: Dim test%\n",
            "Dim x As String ' inline suffix Dim y%\n",
        ]
        issues = check_type_suffixes("test.bas", lines)
        assert len(issues) == 2
        assert issues[0].rule_id == "CL001"
        assert "Obsolete type declaration suffix" in issues[0].message

    def test_fragile_selection(self):
        lines = [
            "    Range(\"A1\").Select\n",
            "    Selection.Value = 5\n",
            "    ' Commented: Range(\"A1\").Select\n",
            "    x = 1 ' inline: Range(\"A1\").Select\n",
        ]
        issues = check_fragile_selection("test.bas", lines)
        assert len(issues) == 2
        assert all(i.rule_id == "CL002" for i in issues)

    def test_silent_error_suppression(self):
        # Unverified (no Err check or reset in 5 lines)
        lines1 = [
            "On Error Resume Next\n",
            "x = 1 / 0\n",
            "y = 2\n",
        ]
        assert len(check_silent_error_suppression("test.bas", lines1)) == 1

        # Verified by GoTo 0
        lines2 = [
            "On Error Resume Next\n",
            "x = 1 / 0\n",
            "On Error GoTo 0\n",
        ]
        assert len(check_silent_error_suppression("test.bas", lines2)) == 0

        # Verified by checking Err.Number
        lines3 = [
            "On Error Resume Next\n",
            "x = 1 / 0\n",
            "If Err.Number <> 0 Then\n",
        ]
        assert len(check_silent_error_suppression("test.bas", lines3)) == 0

    def test_unused_local_variables(self):
        lines = [
            "Public Sub Run()\n",
            "    Dim x As Long\n",
            "    Dim y As String\n",
            '    y = "test"\n',
            "End Sub\n",
        ]
        issues = check_unused_local_variables("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "DC001"
        assert "Unused local variable 'x'" in issues[0].message

    def test_empty_procedures(self):
        lines = [
            "Public Sub EmptySub()\n",
            "End Sub\n",
            "Public Sub NonEmptySub()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "End Sub\n",
        ]
        issues = check_empty_procedures("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "DC002"
        assert "Empty procedure 'EmptySub'" in issues[0].message

    def test_dead_procedures(self, tmp_path):
        from xlvbatools.analysis.preflight import lint_files
        
        modules_dir = tmp_path / "modules"
        classes_dir = tmp_path / "classes"
        modules_dir.mkdir()
        classes_dir.mkdir()
        
        mod_content = (
            "Attribute VB_Name = \"modTest\"\n"
            "Option Explicit\n"
            "Public Sub MainEntryPoint()\n"
            "    Call HelperUsed\n"
            "End Sub\n"
            "Private Sub HelperUsed()\n"
            "    Dim x As Long\n"
            "    x = 1\n"
            "End Sub\n"
            "Private Sub UnusedHelper()\n"
            "    Dim y As Long\n"
            "    y = 2\n"
            "End Sub\n"
        )
        with open(modules_dir / "modTest.bas", "w", encoding="utf-8") as f:
            f.write(mod_content)
            
        issues = lint_files(str(tmp_path))
        rule_ids = {i.rule_id for i in issues}
        assert "DC003" in rule_ids
        
        dead_procs = [i.procedure for i in issues if i.rule_id == "DC003"]
        assert "UnusedHelper" in dead_procs
        assert "HelperUsed" not in dead_procs
        assert "MainEntryPoint" not in dead_procs

    def test_consecutive_blank_lines(self):
        lines = [
            "Option Explicit\n",
            "\n",
            "\n",  # Line 3 (second consecutive blank line)
            "Public Sub Test()\n",
            "End Sub\n",
        ]
        issues = check_consecutive_blank_lines("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD015"
        assert issues[0].line_num == 3

    def test_double_spacing(self):
        lines = [
            "Public Sub Test()\n",
            "    x = 1\n",
            "\n",  # line 3
            "    y = 2\n",
            "\n",  # line 5
            "    z = 3\n",
            "\n",  # line 7
            "    End Sub\n",
        ]
        issues = check_double_spacing("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "SD016"
        assert issues[0].line_num == 3


@pytest.mark.unit
class TestConstAfterExec:
    """CS001: Const after executable statement."""

    def test_const_at_top_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Const MAX_VAL As Long = 100\n",
            "    Dim x As Long\n",
            "    x = MAX_VAL\n",
            "End Sub\n",
        ]
        issues = check_const_after_exec("test.bas", lines)
        assert len(issues) == 0

    def test_const_after_exec_warns(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "    Const MAX_VAL As Long = 100\n",
            "End Sub\n",
        ]
        issues = check_const_after_exec("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "CS001"


@pytest.mark.unit
class TestUndeclaredVariables:
    """UV001: Undeclared variable usage."""

    def test_all_declared_passes(self):
        lines = [
            "Option Explicit\n",
            "Public Sub Test()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "End Sub\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        assert len(issues) == 0

    def test_undeclared_variable_errors(self):
        lines = [
            "Option Explicit\n",
            "Public Sub Test()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "    filePath = \"test\"\n",
            "End Sub\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "UV001"
        assert "filePath" in issues[0].message

    def test_no_option_explicit_skips(self):
        lines = [
            "Public Sub Test()\n",
            "    filePath = \"test\"\n",
            "End Sub\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        assert len(issues) == 0

    def test_for_loop_variable_detected(self):
        lines = [
            "Option Explicit\n",
            "Public Sub Test()\n",
            "    For ii = 1 To 10\n",
            "    Next ii\n",
            "End Sub\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        assert len(issues) == 1
        assert "ii" in issues[0].message

    def test_parameter_not_flagged(self):
        lines = [
            "Option Explicit\n",
            "Public Sub Test(ByVal x As Long)\n",
            "    x = x + 1\n",
            "End Sub\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        assert len(issues) == 0

    def test_function_return_value_not_flagged(self):
        """Assigning to the function name is the VBA return idiom, not an undeclared var."""
        lines = [
            "Option Explicit\n",
            "Public Function SafeDbl(ByVal val As Variant) As Double\n",
            "    SafeDbl = CDbl(val)\n",
            "End Function\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        assert len(issues) == 0

    def test_property_get_return_not_flagged(self):
        """Property Get also uses name = value for return."""
        lines = [
            "Option Explicit\n",
            "Public Property Get Name() As String\n",
            "    Name = m_name\n",
            "End Property\n",
        ]
        issues = check_undeclared_variables("test.bas", lines)
        # m_name might be flagged (module-level), but Name should not
        flagged_names = [i.message for i in issues]
        assert not any("'Name'" in m for m in flagged_names)


@pytest.mark.unit
class TestErrorHandler:
    """EH001: Missing error handler."""

    def test_public_with_handler_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    On Error GoTo ErrHandler\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "    Exit Sub\n",
            "ErrHandler:\n",
            "    Err.Raise Err.Number\n",
            "End Sub\n",
        ]
        issues = check_error_handler("test.bas", lines)
        assert len(issues) == 0

    def test_public_without_handler_warns(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "End Sub\n",
        ]
        issues = check_error_handler("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "EH001"

    def test_private_without_handler_passes(self):
        lines = [
            "Private Sub Helper()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "End Sub\n",
        ]
        issues = check_error_handler("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestFileDialogGuard:
    """FD001: FileDialog without UserControl guard."""

    def test_guarded_filedialog_passes(self):
        lines = [
            "Private Sub Test()\n",
            "    If Not Application.UserControl Then Exit Sub\n",
            "    Application.FileDialog(msoFileDialogOpen).Show\n",
            "End Sub\n",
        ]
        issues = check_filedialog_guard("test.bas", lines)
        assert len(issues) == 0

    def test_unguarded_filedialog_warns(self):
        lines = [
            "Private Sub Test()\n",
            "    Application.FileDialog(msoFileDialogOpen).Show\n",
            "End Sub\n",
        ]
        issues = check_filedialog_guard("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "FD001"


@pytest.mark.unit
class TestImprovedOptionExplicit:
    """OE001 improvements: no Dim required, impact assessment."""

    def test_module_with_assignments_but_no_dim(self):
        """OE001 should fire even without Dim statements."""
        lines = [
            "Public Sub Test()\n",
            "    filePath = \"test\"\n",
            "End Sub\n",
        ]
        issues = check_option_explicit("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "OE001"

    def test_impact_assessment_in_message(self):
        """OE001 should list undeclared variables in IMPACT note."""
        lines = [
            "Public Sub Test()\n",
            "    Dim x As Long\n",
            "    x = 1\n",
            "    filePath = \"test\"\n",
            "End Sub\n",
        ]
        issues = check_option_explicit("test.bas", lines)
        assert len(issues) == 1
        assert "IMPACT" in issues[0].message
        assert "filePath" in issues[0].message


@pytest.mark.unit
class TestImprovedImplicitVariant:
    """PF002 improvements: now catches Const without type."""

    def test_const_without_type_warns(self):
        lines = [
            "Public Sub Test()\n",
            "    Const ForReading = 1\n",
            "End Sub\n",
        ]
        issues = check_implicit_variant("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "PF002"
        assert "ForReading" in issues[0].message

    def test_const_with_type_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Const ForReading As Long = 1\n",
            "End Sub\n",
        ]
        issues = check_implicit_variant("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestEntryPointWhitelist:
    """DC003 entry-point detection."""

    def test_event_handlers_recognized(self):
        assert _is_entry_point("Worksheet_Change") is True
        assert _is_entry_point("Workbook_Open") is True
        assert _is_entry_point("CommandButton1_Click") is True
        assert _is_entry_point("Worksheet_SelectionChange") is True

    def test_regular_procs_not_entry_points(self):
        assert _is_entry_point("CalculateWeight") is False
        assert _is_entry_point("ParseLine") is False

    def test_named_entry_points_recognized(self):
        assert _is_entry_point("OnRetrieve") is True
        assert _is_entry_point("Main") is True


@pytest.mark.unit
class TestReservedKeywords:
    """RK001: Reserved keywords in variable/parameter declarations."""

    def test_normal_variable_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim myVal As Long\n",
            "End Sub\n",
        ]
        issues = check_reserved_keywords("test.bas", lines)
        assert len(issues) == 0

    def test_reserved_variable_fails(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim double As Double\n",
            "End Sub\n",
        ]
        issues = check_reserved_keywords("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "RK001"
        assert "double" in issues[0].message.lower()

    def test_reserved_parameter_fails(self):
        lines = [
            "Public Sub Test(ByVal string As String)\n",
            "End Sub\n",
        ]
        issues = check_reserved_keywords("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "RK001"
        assert "string" in issues[0].message.lower()

    def test_optional_byval_parameter_passes(self):
        lines = [
            "Public Sub Test(Optional ByVal myVal As Long = 0)\n",
            "End Sub\n",
        ]
        issues = check_reserved_keywords("test.bas", lines)
        assert len(issues) == 0


@pytest.mark.unit
class TestInvalidOutsideProcedure:
    """IP001: Executable statement outside procedure."""

    def test_valid_declarations_pass(self):
        lines = [
            "Option Explicit\n",
            "Dim x As Long\n",
            "Const MY_CONST As Double = 1.0\n",
            "Type MyType\n",
            "    member As String\n",
            "End Type\n",
            "Public Sub Test()\n",
            "    x = 42\n",
            "End Sub\n",
        ]
        issues = check_invalid_outside_procedure("test.bas", lines)
        assert len(issues) == 0

    def test_executable_outside_fails(self):
        lines = [
            "Option Explicit\n",
            "Dim x As Long\n",
            "x = 42\n",
            "Public Sub Test()\n",
            "End Sub\n",
        ]
        issues = check_invalid_outside_procedure("test.bas", lines)
        assert len(issues) == 1
        assert issues[0].rule_id == "IP001"


@pytest.mark.unit
class TestDuplicateProcedures:
    """DP001: Duplicate public procedures."""

    def test_duplicate_public_procedures_fails(self, tmp_path):
        from xlvbatools.analysis.preflight import lint_files
        
        # Create temporary modules
        mod1 = tmp_path / "mod1.bas"
        mod1.write_text("Public Sub DuplicateProc()\nEnd Sub\n", encoding="utf-8")
        mod2 = tmp_path / "mod2.bas"
        mod2.write_text("Public Sub DuplicateProc()\nEnd Sub\n", encoding="utf-8")
        
        issues = lint_files(str(tmp_path))
        dup_issues = [i for i in issues if i.rule_id == "DP001"]
        assert len(dup_issues) == 1
        assert dup_issues[0].rule_id == "DP001"
        assert "DuplicateProc" in dup_issues[0].message

    def test_duplicate_private_procedures_passes(self, tmp_path):
        from xlvbatools.analysis.preflight import lint_files
        
        mod1 = tmp_path / "mod1.bas"
        mod1.write_text("Private Sub DuplicateProc()\nEnd Sub\n", encoding="utf-8")
        mod2 = tmp_path / "mod2.bas"
        mod2.write_text("Private Sub DuplicateProc()\nEnd Sub\n", encoding="utf-8")
        
        issues = lint_files(str(tmp_path))
        dup_issues = [i for i in issues if i.rule_id == "DP001"]
        assert len(dup_issues) == 0


@pytest.mark.unit
class TestDuplicateDeclarations:
    """DV001: VBA names are unique inside each declaration scope."""

    def test_local_cannot_redeclare_parameter(self):
        issues = check_duplicate_declarations("modExample.bas", [
            "Option Explicit\n",
            "Public Sub Work(ByVal FileCount As Long)\n",
            "    Dim filecount As Long\n",
            "End Sub\n",
        ])
        assert len(issues) == 1
        assert issues[0].rule_id == "DV001"
        assert issues[0].severity == "ERROR"
        assert "first declared as parameter at line 2" in issues[0].message

    def test_duplicate_parameters_are_case_insensitive(self):
        issues = check_duplicate_declarations("modExample.bas", [
            "Public Function Work(ByVal value As Long, ByRef VALUE As Long) As Long\n",
            "End Function\n",
        ])
        assert len(issues) == 1
        assert issues[0].line_num == 1

    def test_duplicate_local_on_colon_separated_line_fails(self):
        issues = check_duplicate_declarations("modExample.bas", [
            "Private Sub Work()\n",
            "    Dim result As Long: Static RESULT As Long\n",
            "End Sub\n",
        ])
        assert len(issues) == 1
        assert "local variable" in issues[0].message

    def test_same_local_name_in_separate_procedures_passes(self):
        issues = check_duplicate_declarations("modExample.bas", [
            "Private Sub First()\n",
            "    Dim result As Long\n",
            "End Sub\n",
            "Private Sub Second()\n",
            "    Dim result As Long\n",
            "End Sub\n",
        ])
        assert issues == []

    def test_redim_is_not_a_second_declaration(self):
        issues = check_duplicate_declarations("modExample.bas", [
            "Private Sub Work()\n",
            "    Dim values() As Long\n",
            "    ReDim Preserve values(10)\n",
            "End Sub\n",
        ])
        assert issues == []

    def test_multiple_withevents_fields_use_their_real_names(self):
        issues = check_duplicate_declarations("EventSink.cls", [
            "Private WithEvents ExcelApp As Excel.Application\n",
            "Private WithEvents CurrentBook As Excel.Workbook\n",
        ])
        assert issues == []

    def test_multiple_api_declares_are_not_variable_declarations(self):
        issues = check_duplicate_declarations("modWin32.bas", [
            "Private Declare PtrSafe Function GetTickCount Lib \"kernel32\" () As Long\n",
            "Private Declare PtrSafe Function GetCurrentProcessId Lib \"kernel32\" () As Long\n",
        ])
        assert issues == []


@pytest.mark.unit
class TestExportedMetadata:
    """VBE serialization headers are not executable VBA source."""

    @pytest.mark.parametrize(
        ("relative_path", "content"),
        [
            (
                "classes/Worker.cls",
                "VERSION 1.0 CLASS\n"
                "BEGIN\n"
                "  MultiUse = -1  'True\n"
                "END\n"
                'Attribute VB_Name = "Worker"\n'
                "Attribute VB_PredeclaredId = False\n"
                "Option Explicit\n"
                "Public Sub Work()\n"
                "End Sub\n",
            ),
            (
                "sheets/Sheet1.cls",
                "VERSION 1.0 CLASS\n"
                "BEGIN\n"
                "  MultiUse = -1  'True\n"
                "END\n"
                'Attribute VB_Name = "Sheet1"\n'
                "Attribute VB_PredeclaredId = True\n"
                "Option Explicit\n"
                "Private Sub Worksheet_Activate()\n"
                "End Sub\n",
            ),
            (
                "forms/Settings.frm",
                "VERSION 5.00\n"
                "Begin VB.UserForm Settings\n"
                '   Caption = "Settings"\n'
                "   BeginProperty Font\n"
                '      Name = "Arial"\n'
                "   EndProperty\n"
                "End\n"
                'Attribute VB_Name = "Settings"\n'
                "Attribute VB_PredeclaredId = True\n"
                "Option Explicit\n"
                "Private Sub UserForm_Initialize()\n"
                "End Sub\n",
            ),
        ],
    )
    def test_export_metadata_is_ignored(self, tmp_path, relative_path, content):
        from xlvbatools.analysis.preflight import lint_files

        path = tmp_path / relative_path
        path.parent.mkdir(parents=True)
        path.write_text(content, encoding="utf-8")

        issues = lint_files(str(tmp_path), disabled_rules=["DC003"])

        assert [issue for issue in issues if issue.rule_id == "IP001"] == []

    def test_real_executable_after_metadata_keeps_original_line_number(self, tmp_path):
        from xlvbatools.analysis.preflight import lint_files

        path = tmp_path / "Broken.cls"
        path.write_text(
            "VERSION 1.0 CLASS\n"
            "BEGIN\n"
            "  MultiUse = -1  'True\n"
            "END\n"
            'Attribute VB_Name = "Broken"\n'
            "Option Explicit\n"
            "x = 42\n",
            encoding="utf-8",
        )

        issues = lint_files(str(path), disabled_rules=["DC003"])
        invalid = [issue for issue in issues if issue.rule_id == "IP001"]

        assert len(invalid) == 1
        assert invalid[0].line_num == 7


@pytest.mark.unit
class TestClassMembers:
    """SM001/SM002: Class member validation."""

    def test_valid_member_call_passes(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim model As MyClass\n",
            "    model.Calculate\n",
            "End Sub\n",
        ]
        class_registry = {"myclass": {"calculate"}}
        issues = check_class_members("test.bas", lines, class_registry=class_registry)
        assert len(issues) == 0

    def test_invalid_member_call_fails(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim model As MyClass\n",
            "    model.InvalidMethod\n",
            "End Sub\n",
        ]
        class_registry = {"myclass": {"calculate"}}
        issues = check_class_members("test.bas", lines, class_registry=class_registry)
        assert len(issues) == 1
        assert issues[0].rule_id == "SM001"
        assert "InvalidMethod" in issues[0].message
        assert "myclass" in issues[0].message

    def test_invalid_member_under_resume_next_raises_sm002(self):
        lines = [
            "Public Sub Test()\n",
            "    Dim model As MyClass\n",
            "    On Error Resume Next\n",
            "    model.InvalidMethod\n",
            "End Sub\n",
        ]
        class_registry = {"myclass": {"calculate"}}
        issues = check_class_members("test.bas", lines, class_registry=class_registry)
        assert len(issues) == 1
        assert issues[0].rule_id == "SM002"


@pytest.mark.unit
def test_statement_boundaries_preserve_locations_and_ignore_noncode():
    lines = [
        "Option Explicit",
        "' a comment ending in _",
        "Public Static Function GetCount(ByVal x As Long) As Long",
        '    Debug.Print "MsgBox: Selection ""ActiveSheet"""',
        "    GetCount = x ' : invented = 2",
        "    Set missing = Nothing: Set MISSING = Nothing",
        "    For Each element In CollectionValue",
        "    Next element",
        "End Sub",
    ]
    findings = run_all_rules("example.bas", lines)
    selected = [(i.rule_id, i.line_num, i.procedure) for i in findings
                if i.rule_id in {"SB001", "UV001", "PF001", "CL002", "PF003"}]
    assert sorted(selected) == [("SB001", 9, "GetCount"), ("UV001", 6, "GetCount"),
                                ("UV001", 7, "GetCount")]


@pytest.mark.unit
def test_continued_declaration_and_typed_suffix():
    lines = ["Option Explicit", "Sub Run()", "Dim count _", "As Long", "Dim label$",
             "count = 2", 'label = "ok"', "End Sub"]
    assert not [i for i in run_all_rules("m.bas", lines) if i.rule_id in {"UV001", "PF002"}]


@pytest.mark.unit
def test_ui_guards_follow_procedure_and_if_branches():
    lines = ["Sub A()", "If application.usercontrol Then", 'MsgBox "yes"', "Else",
             'MsgBox "no"', "End If", "End Sub", "Sub B()", "' Application.UserControl",
             "Debug.Print activecell.Value", "Application.FileDialog(1).Show", "End Sub"]
    issues = run_all_rules("m.bas", lines)
    assert sorted((i.rule_id, i.line_num) for i in issues if i.rule_id in {"PF001","FD001","PF003"}) == [
        ("FD001", 11), ("PF001", 5), ("PF003", 10)]


@pytest.mark.unit
def test_class_member_scope_shadowing_and_independent_error_handlers():
    code = ["Private obj As First", "Public Sub A()", "On Error Resume Next",
            "obj.Invalid", "End Sub", "Public Sub B(ByVal obj As Second)",
            "obj.Valid", 'Debug.Print "obj.Invalid"', "obj.Missing", "End Sub"]
    registry = {"first": {"other"}, "second": {"valid"}}
    assert [(i.rule_id, i.line_num) for i in check_class_members("m.bas", code, registry)] == [
        ("SM002", 4), ("SM001", 9)]


@pytest.mark.unit
def test_error_check_does_not_match_strings_indentation_or_other_procedures():
    code = ["Sub A()", "    On Error Resume Next", '    Debug.Print "error"',
            "End Sub", "Sub B()", "Debug.Print Err.Number", "End Sub"]
    assert [i.line_num for i in run_all_rules("m.bas", code) if i.rule_id == "SF001"] == [2]


@pytest.mark.unit
def test_single_line_procedure_and_named_arguments():
    from xlvbatools.analysis.rules import _split_colon_statements

    assert check_unbalanced_blocks("m.bas", ["Sub A(): Foo x:=#12:30:00#: End Sub"]) == []
    assert _split_colon_statements("Foo x:=#12:30:00#: y = [a:b] ' : fake") == [
        "Foo x:=#12:30:00#", " y = [a:b]"]


@pytest.mark.unit
def test_conditional_declarations_only_conflict_on_compatible_branches():
    code = ["Sub A()", "#If Win64 Then", "Dim handle As LongPtr", "#Else",
            "Dim handle As Long", "Dim HANDLE As Long", "#End If", "Dim Handle As Long", "End Sub"]
    assert [i.line_num for i in check_duplicate_declarations("m.bas", code)] == [6, 8]


@pytest.mark.unit
def test_modal_call_in_condition_or_after_optional_loop_guard_is_visible():
    code = ["Sub A(): MsgBox 1: End Sub", "Sub B()", "For n = 1 To 0",
            "If Not Application.UserControl Then Exit Sub", "Next",
            "If MsgBox(2) Then", "End If", "End Sub"]
    assert [issue.line_num for issue in check_msgbox("m.bas", code)] == [1, 6]
