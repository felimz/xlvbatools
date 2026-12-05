"""
VBA Static Analysis Rules
===========================
Configurable rule definitions for the VBA linter. Each rule is a function
that receives lines + context and yields VBAIssue instances.

Built-in rules:
    DS001  Dim after executable statement (declaration placement)
    CS001  Const after executable statement (same principle as DS001)
    LC001  Orphaned line continuation (missing space before _)
    SB001  Unbalanced Sub/Function...End blocks
    PF001  MsgBox call (should use Debug.Print or logging in headless mode)
    PF002  Implicit Variant (Dim/Const without As clause)
    PF003  ActiveSheet/ActiveCell usage (fragile, prefer explicit references)
    OE001  Option Explicit missing (with impact assessment)
    UV001  Undeclared variable usage (compile error with Option Explicit)
    DV001  Duplicate declaration in one VBA scope (compile error)
    BK001  Block-level variable declaration (hoisting vulnerability)
    SD002  Multiple variable declarations on a single line
    PF004  Avoid Integer data type (use Long to avoid silent promotion)
    SD005  Parameter passing modifier missing (explicit ByVal/ByRef required)
    SD006  Access modifier missing on procedure (implicitly Public)
    SD010  Line exceeds maximum length limit
    SD014  Avoid obsolete Call keyword for procedure invocation
    SC001  Hardcoded secret or credential literal warning
    SC002  Absolute file path usage
    CL001  Avoid obsolete Hungarian type suffixes (%, &, $, etc.)
    CL002  Fragile Selection/Select code patterns
    SF001  Silent error suppression (On Error Resume Next with no check)
    EH001  Missing error handler in Public procedure
    FD001  FileDialog without UserControl guard
    DC001  Unused local variable declaration
    DC002  Empty Sub or Function body
    DC003  Dead procedure with zero incoming calls (entry-point aware)
    SD015  Multiple consecutive blank lines
    SD016  Double-spaced code blocks (alternating blank lines)
"""

from __future__ import annotations

import re
import logging
from typing import TYPE_CHECKING, List, Callable

from xlvbatools.analysis._builtins import VBA_RULE_BUILTINS as _VBA_BUILTINS
from xlvbatools.analysis.issue import VBAIssue

if TYPE_CHECKING:
    from xlvbatools.analysis.project_context import VBAProjectIndex

logger = logging.getLogger(__name__)

# VBA reserved keywords that should not be used as variable names
VBA_RESERVED = {
    "and", "as", "boolean", "byref", "byte", "byval", "call", "case", "class",
    "const", "currency", "date", "debug", "declare", "dim", "do", "double",
    "each", "else", "elseif", "empty", "end", "enum", "erase", "error",
    "event", "exit", "false", "for", "friend", "function", "get", "global",
    "goto", "if", "implements", "in", "integer", "is", "let", "lib", "like",
    "long", "loop", "lset", "me", "mod", "new", "next", "not", "nothing",
    "null", "object", "on", "option", "optional", "or", "paramarray",
    "preserve", "print", "private", "property", "public", "raiseevent",
    "redim", "rem", "resume", "rset", "select", "set", "single", "static",
    "step", "stop", "string", "sub", "then", "to", "true", "type",
    "typeof", "until", "variant", "wend", "while", "with", "xor",
}

# Proc start patterns
_PROC_START_RE = re.compile(
    r"^(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?P<kind>Sub|Function|Property\s+(?:Get|Let|Set))\s+(?P<name>\w+)",
    re.IGNORECASE,
)
_PROC_END_RE = re.compile(r"^End\s+(Sub|Function|Property)\b", re.IGNORECASE)

# Dim pattern
_DIM_RE = re.compile(r"^\s*Dim\s+", re.IGNORECASE)
_DIM_AS_RE = re.compile(r"\bAs\s+\w+", re.IGNORECASE)

# Other patterns
_OPTION_EXPLICIT_RE = re.compile(r"^Option\s+Explicit", re.IGNORECASE)
_MSGBOX_RE = re.compile(r"\bMsgBox\b", re.IGNORECASE)
_ACTIVESHEET_RE = re.compile(r"\b(ActiveSheet|ActiveCell|ActiveWorkbook)\b", re.IGNORECASE)
_LINE_CONT_RE = re.compile(r"[^ ]_\s*$")
_INTEGER_DECL_RE = re.compile(r"\bAs\s+Integer\b", re.IGNORECASE)
_CALL_RE = re.compile(r"^\s*Call\s+\w+", re.IGNORECASE)


# Block patterns
_BLOCK_START_PATTERNS = [
    (re.compile(r"^\s*If\s+.+?\s+Then\s*('|$)", re.IGNORECASE), "If"),
    (re.compile(r"^\s*For\s+", re.IGNORECASE), "For"),
    (re.compile(r"^\s*Do\b", re.IGNORECASE), "Do"),
    (re.compile(r"^\s*While\b", re.IGNORECASE), "While"),
    (re.compile(r"^\s*With\s+", re.IGNORECASE), "With"),
    (re.compile(r"^\s*Select\s+Case\b", re.IGNORECASE), "Select"),
]

_BLOCK_END_PATTERNS = [
    (re.compile(r"^\s*End\s+If\b", re.IGNORECASE), "If"),
    (re.compile(r"^\s*Next\b", re.IGNORECASE), "For"),
    (re.compile(r"^\s*Loop\b", re.IGNORECASE), "Do"),
    (re.compile(r"^\s*Wend\b", re.IGNORECASE), "While"),
    (re.compile(r"^\s*End\s+With\b", re.IGNORECASE), "With"),
    (re.compile(r"^\s*End\s+Select\b", re.IGNORECASE), "Select"),
]



class _ModuleLines(list):
    """Physical source with a reusable logical-line view for this rule pass."""

    def __init__(self, lines):
        super().__init__(lines)
        self.logical = _get_logical_lines(lines)
        self.statements = list(_iter_statements(self.logical))


def _get_logical_lines(lines: List[str]) -> List[tuple[int, str]]:
    """Group physical lines ending with ' _' into logical lines.

    Returns a list of tuples: (original_line_num, joined_line_text)
    """
    if isinstance(lines, _ModuleLines):
        return lines.logical
    logical_lines = []
    current_parts = []
    start_line_num = None

    for i, raw_line in enumerate(lines, start=1):
        line_rstrip = raw_line.rstrip()

        # Check if the line ends with continuation character ' _'
        is_continuation = line_rstrip.endswith(" _") and _strip_trailing_comment(line_rstrip) == line_rstrip

        # Strip the trailing continuation character if present
        clean_line = line_rstrip[:-1] if is_continuation else line_rstrip

        if start_line_num is None:
            start_line_num = i

        current_parts.append(clean_line)

        if not is_continuation:
            joined_text = "".join(current_parts)
            logical_lines.append((start_line_num, joined_text))
            current_parts = []
            start_line_num = None

    if current_parts:
        logical_lines.append((start_line_num or len(lines), "".join(current_parts)))

    return logical_lines


_SUFFIX_TYPES = {
    "%": "Integer", "&": "Long", "@": "Currency", "!": "Single",
    "#": "Double", "$": "String", "^": "LongLong",
}


def _parse_vba_declarations(line: str) -> List[tuple[str, str | None]]:
    """Parse a VBA declaration line (Dim, Private, Public, Const, Static, ReDim)
    and return a list of tuples: (var_name, var_type_or_none)
    """
    stripped = line.strip()
    if _PROC_START_RE.match(stripped) or re.match(
        r"^(Public\s+|Private\s+|Friend\s+|Static\s+)?"
        r"(Sub|Function|Property|Type|Enum|Event|Declare)\s+",
        stripped,
        re.IGNORECASE,
    ):
        return []
    m = re.match(
        r"^(Dim|Private|Public|Global|Static|ReDim|Const)\s+(.+)$", stripped, re.IGNORECASE
    )
    if not m:
        return []

    decl_body = _code_tokens(m.group(2))
    if decl_body.lower().startswith("withevents "):
        decl_body = decl_body[len("withevents "):].strip()
    if decl_body.lower().startswith("const "):
        decl_body = decl_body[len("const "):].strip()
    if m.group(1).lower() == "redim" and decl_body.lower().startswith("preserve "):
        decl_body = decl_body[len("preserve "):].strip()

    parts = _split_top_level_commas(decl_body)

    results = []
    for part in parts:
        part = part.strip()
        var_match = re.match(r"^(\w+)", part)
        if var_match:
            var_name = var_match.group(1)
            suffix = part[var_match.end():][:1]
            rest = re.sub(r"^\w+\s*\([^)]*\)", "", part).strip()
            type_match = re.search(r"\bAs\s+(?:New\s+)?(\w+)", rest, re.IGNORECASE)
            var_type = type_match.group(1) if type_match else _SUFFIX_TYPES.get(suffix)
            results.append((var_name, var_type))
    return results


def _split_top_level_commas(text: str) -> list[str]:
    """Split a VBA list without splitting array bounds or string defaults."""
    parts: list[str] = []
    current: list[str] = []
    paren_depth = 0
    in_string = False
    index = 0
    while index < len(text):
        char = text[index]
        if char == '"':
            if in_string and index + 1 < len(text) and text[index + 1] == '"':
                current.extend(('"', '"'))
                index += 2
                continue
            in_string = not in_string
        elif not in_string:
            if char == "(":
                paren_depth += 1
            elif char == ")":
                paren_depth = max(0, paren_depth - 1)
            elif char == "," and paren_depth == 0:
                parts.append("".join(current))
                current = []
                index += 1
                continue
        current.append(char)
        index += 1
    if current:
        parts.append("".join(current))
    return parts


def _extract_param_list(signature: str) -> str:
    """Return the balanced top-level parameter list from one VBA procedure signature."""
    code = _strip_trailing_comment(signature)
    start = code.find("(")
    if start < 0:
        return ""

    depth = 0
    in_string = False
    index = start
    while index < len(code):
        char = code[index]
        if char == '"':
            if in_string and index + 1 < len(code) and code[index + 1] == '"':
                index += 2
                continue
            in_string = not in_string
        elif not in_string:
            if char == "(":
                depth += 1
            elif char == ")":
                depth -= 1
                if depth == 0:
                    return code[start + 1:index]
        index += 1
    return ""


def _procedure_parameters(signature: str) -> list[str]:
    """Return parameter names from one joined VBA procedure signature."""
    params_str = _extract_param_list(signature)
    if not params_str:
        return []

    parameters: list[str] = []
    for raw_parameter in _split_top_level_commas(params_str):
        parameter = raw_parameter.strip()
        while True:
            stripped = re.sub(
                r"^(Optional|ParamArray|ByVal|ByRef)\s+",
                "",
                parameter,
                count=1,
                flags=re.IGNORECASE,
            )
            if stripped == parameter:
                break
            parameter = stripped.strip()
        match = re.match(r"^(\w+)", parameter)
        if match:
            parameters.append(match.group(1))
    return parameters


_DeclarationScope = dict[str, list[tuple[str, int, dict[int, int]]]]


def check_duplicate_declarations(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """DV001: Duplicate names in one module or procedure scope."""
    issues: list[VBAIssue] = []
    # A declaration can appear in multiple mutually exclusive compiler branches.
    module_declarations: _DeclarationScope = {}
    procedure_declarations: _DeclarationScope | None = None
    branch_path: dict[int, int] = {}
    procedure_name = ""

    def record(
        name: str,
        kind: str,
        line_num: int,
        scope: _DeclarationScope,
    ) -> None:
        normalized = name.casefold()
        entries = scope.setdefault(normalized, [])
        for previous_kind, previous_line, previous_path in entries:
            if all(branch_path.get(key, arm) == arm for key, arm in previous_path.items()):
                break
        else:
            entries.append((kind, line_num, branch_path.copy()))
            return
        location = (
            f"procedure '{procedure_name}'"
            if procedure_declarations is not None
            else "module scope"
        )
        issues.append(VBAIssue(
            rule_id="DV001",
            severity="ERROR",
            module=rel_path,
            line_num=line_num,
            message=(
                f"Duplicate declaration '{name}' in {location}; first declared "
                f"as {previous_kind} at line {previous_line}. VBA cannot compile "
                "two declarations with the same name in one scope."
            ),
        ))

    for line_num, statement in _statements(lines):
        if re.match(r"^#If\b", statement, re.I):
            branch_path[line_num] = 0
            continue
        if branch_path and re.match(r"^#Else(?:If)?\b", statement, re.I):
            branch_path[next(reversed(branch_path))] += 1
            continue
        if branch_path and re.match(r"^#End\s+If\b", statement, re.I):
            branch_path.popitem()
            continue
        if _PROC_START_RE.match(statement):
            procedure_name = _extract_proc_name(statement)
            procedure_declarations = {}
            for parameter in _procedure_parameters(statement):
                record(parameter, "parameter", line_num, procedure_declarations)
            continue
        if _PROC_END_RE.match(statement):
            procedure_declarations = None
            procedure_name = ""
            continue

        # ReDim changes array storage; it is not a new declaration.
        if re.match(r"^ReDim\b", statement, re.IGNORECASE):
            continue
        declarations = _parse_vba_declarations(statement)
        target_scope = (
            procedure_declarations
            if procedure_declarations is not None
            else module_declarations
        )
        kind = "local variable" if procedure_declarations is not None else "module variable"
        if re.match(r"^(Public\s+|Private\s+)?Const\b|^Const\b", statement, re.IGNORECASE):
            kind = "local constant" if procedure_declarations is not None else "module constant"
        for name, _ in declarations:
            record(name, kind, line_num, target_scope)

    return issues


def _late_declarations(lines, wanted):
    procedure = None
    saw_executable = False
    for number, statement in _statements(lines):
        start = _PROC_START_RE.match(statement)
        if start:
            procedure = start.group("name")
            saw_executable = False
        elif _PROC_END_RE.match(statement):
            procedure = None
        elif procedure and not statement.startswith("#"):
            keyword = statement.split()[0].casefold()
            if keyword in {"dim", "const", "static"}:
                if saw_executable and keyword == wanted:
                    yield number, procedure
            else:
                saw_executable = True


def check_dim_after_exec(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """DS001: Dim statement after executable code in a procedure."""
    return [
        VBAIssue(rule_id="DS001", severity="WARNING", module=rel_path, line_num=number,
                 message=f"Dim after executable statement in procedure '{procedure}'. "
                         "Group local declarations at the beginning of the procedure.")
        for number, procedure in _late_declarations(lines, "dim")
    ]


def check_const_after_exec(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """CS001: Const statement after executable code in a procedure."""
    return [
        VBAIssue(rule_id="CS001", severity="WARNING", module=rel_path, line_num=number,
                 message=f"Const after executable statement in procedure '{procedure}'. "
                         "Group local declarations at the beginning of the procedure.")
        for number, procedure in _late_declarations(lines, "const")
    ]


def check_line_continuation(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """LC001: Orphaned line continuation (no space before _)."""
    issues = []
    for i, raw_line in enumerate(lines, start=1):
        line = _strip_trailing_comment(raw_line)
        if line.endswith("_") and not line.endswith(" _"):
            # Skip if the underscore is inside a string
            if not _inside_string(line):
                issues.append(VBAIssue(
                    rule_id="LC001",
                    severity="WARNING",
                    module=rel_path,
                    line_num=i,
                    message="Possible orphaned line continuation. In VBA, a continuation character ('_') must be preceded by exactly one space to form a valid multiline wrap. "
                            "ACTION: Prepend a single space before the underscore character (e.g., change 'x_' to 'x _').",
                ))
    return issues


def check_unbalanced_blocks(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SB001: Unbalanced Sub/Function...End blocks."""
    issues = []
    opening = None
    for i, statement in _statements(lines):
        start = _PROC_START_RE.match(statement)
        end = _PROC_END_RE.match(statement)
        if start:
            if opening:
                issues.append(VBAIssue(rule_id="SB001", severity="ERROR", module=rel_path,
                                       line_num=i, message=f"Procedure starts before '{opening[1]}' ends."))
            opening = (i, start.group("name"), start.group("kind").split()[0])
        elif end:
            if opening is None:
                issues.append(VBAIssue(rule_id="SB001", severity="ERROR", module=rel_path,
                                       line_num=i, message=f"'{end.group()}' without a matching start statement."))
            elif end.group(1).casefold() != opening[2].casefold():
                issues.append(VBAIssue(rule_id="SB001", severity="ERROR", module=rel_path,
                                       line_num=i, message=f"'{opening[1]}' requires 'End {opening[2]}', found '{end.group()}'."))
            opening = None
    if opening:
        issues.append(VBAIssue(rule_id="SB001", severity="ERROR", module=rel_path,
                               line_num=opening[0], message=f"Procedure '{opening[1]}' lacks a corresponding 'End {opening[2]}'."))
    return issues


_USER_IF = re.compile(r"^If\s+(Not\s+)?Application\s*\.\s*UserControl\s+Then\b(.*)$", re.I)


def _ui_statements(lines):
    for number, line in _get_logical_lines(lines):
        parts = _split_colon_statements(line)
        for index, part in enumerate(parts):
            code = _code_tokens(part)
            if re.match(r"^If\b", code, re.I):
                # All remaining statements on a single-line If belong to its arms.
                yield number, _code_tokens(":".join(parts[index:]))
                break
            yield number, code


_EXIT_PROC_RE = re.compile(r"^Exit\s+(?:Sub|Function|Property)\b", re.IGNORECASE)


def _unguarded_ui_calls(lines, pattern):
    """Recognize simple interactive branches and procedure-level early exits."""
    branches: list[bool | None] = []
    loop_depth = 0
    early_exit = False
    # Track a top-level multiline `If Not Application.UserControl Then \n Exit Sub \n End If`.
    pending_early_exit: bool | None = None
    for number, code in _ui_statements(lines):
        if _PROC_START_RE.match(code) or _PROC_END_RE.match(code):
            branches.clear()
            loop_depth = 0
            early_exit = False
            pending_early_exit = None
            continue
        if re.match(r"^(For|Do|While|Select\s+Case)\b", code, re.I):
            loop_depth += 1
            if pending_early_exit is not None:
                pending_early_exit = None
        elif re.match(r"^(Next|Loop|Wend|End\s+Select)\b", code, re.I):
            loop_depth = max(0, loop_depth - 1)
        if re.match(r"^End\s+If\b", code, re.I):
            if branches:
                branches.pop()
                if not branches and pending_early_exit is True:
                    early_exit = True
                if not branches:
                    pending_early_exit = None
            continue
        if re.match(r"^Else(?:If)?\b", code, re.I) and branches:
            if len(branches) == 1:
                pending_early_exit = None
            prior = branches[-1]
            branches[-1] = (not prior) if prior is not None and code.casefold() == "else" else None
        guard = _USER_IF.match(code)
        if guard and guard[2].strip():
            body = guard[2].strip()
            if (guard[1] and not branches and not loop_depth
                    and re.fullmatch(r"Exit\s+(?:Sub|Function|Property)", body, re.I)):
                early_exit = True
            arms = re.split(r"\bElse\b", body, maxsplit=1, flags=re.I)
            code = arms[0] if guard[1] else (arms[1] if len(arms) > 1 else "")
        if pending_early_exit is False and len(branches) == 1:
            if _EXIT_PROC_RE.fullmatch(code):
                pending_early_exit = True
            elif not re.match(r"^(Else|ElseIf)\b", code, re.I):
                pending_early_exit = None
        if not early_exit and True not in branches and pattern.search(code):
            yield number
        if re.match(r"^If\b.*\bThen$", code, re.I):
            if guard and guard[1] and not branches and not loop_depth:
                pending_early_exit = False
            branches.append((not bool(guard[1])) if guard else None)


def check_msgbox(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """PF001: MsgBox calls (may cause hangs in headless mode)."""
    issues = []
    for i in _unguarded_ui_calls(lines, _MSGBOX_RE):
        issues.append(VBAIssue(
            rule_id="PF001",
            severity="WARNING",
            module=rel_path,
            line_num=i,
            message="Interactive MsgBox call detected. Raw modal dialogs freeze headless COM automation runs because there is no desktop user to click OK. "
                    "ACTION: Place an Application.UserControl guard before this line (e.g., 'If Not Application.UserControl Then Exit Sub') or write to a log file instead.",
        ))
    return issues


def check_implicit_variant(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """PF002: Dim or Const without explicit type (creates implicit Variant)."""
    issues = []
    logical_lines = _statements(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if line.startswith("'") or line.lower().startswith("rem "):
            continue

        is_redim = re.match(r"^\s*ReDim\b", line, re.IGNORECASE) is not None
        if is_redim:
            continue

        # Check Const without type: "Const X = 1" (missing As clause)
        is_const = re.match(r"^\s*(Public\s+|Private\s+)?Const\b", line, re.IGNORECASE) is not None
        if is_const:
            # Extract const name(s) -- pattern: Const Name [As Type] = Value
            const_match = re.match(
                r"^\s*(?:Public\s+|Private\s+)?Const\s+(\w+)\s*(As\s+\w+)?\s*=",
                line, re.IGNORECASE,
            )
            if const_match and const_match.group(2) is None:
                const_name = const_match.group(1)
                if const_name.lower() not in VBA_RESERVED:
                    issues.append(VBAIssue(
                        rule_id="PF002",
                        severity="WARNING",
                        module=rel_path,
                        line_num=i,
                        message=f"Implicit type on Const: '{const_name}' lacks an explicit 'As' type clause. "
                                f"VBA will infer a type from the literal value, but explicit typing prevents ambiguity. "
                                f"ACTION: Add an explicit type (e.g., 'Const {const_name} As Long = ...').",
                    ))
            continue

        # Check Dim without type
        for var_name, var_type in _parse_vba_declarations(line):
            if var_type is None and var_name.lower() not in VBA_RESERVED:
                issues.append(VBAIssue(
                    rule_id="PF002",
                    severity="WARNING",
                    module=rel_path,
                    line_num=i,
                    message=f"Implicit Variant declaration: Variable '{var_name}' lacks an explicit 'As' type clause and will default to Variant. "
                            f"This increases memory overhead and slows execution. ACTION: Declare the variable with an explicit type (e.g., 'Dim {var_name} As Long' or 'Dim {var_name} As Double').",
                ))
    return issues


def check_active_refs(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """PF003: ActiveSheet/ActiveCell/ActiveWorkbook usage."""
    issues = []
    logical_lines = _get_logical_lines(lines)
    for i, raw_line in logical_lines:
        line = _code_tokens(raw_line)
        if line.startswith("'") or line.lower().startswith("rem "):
            continue
        match = _ACTIVESHEET_RE.search(line)
        if match:
            issues.append(VBAIssue(
                rule_id="PF003",
                severity="WARNING",
                module=rel_path,
                line_num=i,
                message=f"Active sheet or focus dependency reference '{match.group()}' detected. Focus-dependent references can lead to flaky automation bugs if the active focus shifts during runtime. "
                        f"ACTION: Prefer explicit sheet qualification (e.g., change to 'ThisWorkbook.Sheets(\"SheetName\").Range(...)').",
            ))
    return issues


def check_block_declarations(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """BK001: Local variable declaration inside control-flow or block structures."""
    issues = []
    in_proc = False
    block_stack: list[str] = []

    logical_lines = _statements(lines)

    for i, raw_line in logical_lines:
        line = raw_line.strip()

        if _PROC_START_RE.match(line):
            in_proc = True
            block_stack = []
            continue

        if _PROC_END_RE.match(line):
            in_proc = False
            block_stack = []
            continue

        if not in_proc:
            continue

        # Check block starts
        matched_start = False
        for pattern, kind in _BLOCK_START_PATTERNS:
            if pattern.match(line):
                block_stack.append(kind)
                matched_start = True
                break

        if matched_start:
            continue

        # Check block ends
        matched_end = False
        for pattern, kind in _BLOCK_END_PATTERNS:
            if pattern.match(line):
                if block_stack and block_stack[-1] == kind:
                    block_stack.pop()
                elif kind in block_stack:
                    while block_stack and block_stack[-1] != kind:
                        block_stack.pop()
                    if block_stack:
                        block_stack.pop()
                matched_end = True
                break

        if matched_end:
            continue

        # Check for Dim inside blocks
        if _DIM_RE.match(line) and block_stack:
            for var_name, _ in _parse_vba_declarations(line):
                issues.append(VBAIssue(
                    rule_id="BK001",
                    severity="WARNING",
                    module=rel_path,
                    line_num=i,
                    message=f"Local variable '{var_name}' declared inside a '{block_stack[-1]}' block. VBA does not support block-level scope, so declaring variables near-use inside loops or conditions falsely implies block limits. "
                            f"ACTION: Move the declaration of '{var_name}' to the top of the procedure outside of all block structures.",
                ))

    return issues


def check_option_explicit(
    rel_path: str,
    lines: List[str],
    project_index: VBAProjectIndex | None = None,
) -> List[VBAIssue]:
    """OE001: Option Explicit missing (with impact assessment)."""
    has_option_explicit = any(_OPTION_EXPLICIT_RE.match(line.strip()) for line in lines)

    if has_option_explicit:
        return []

    # Check if module has any variable usage (Dim, assignments, For loops)
    has_vars = False
    for line in lines:
        stripped = line.strip()
        if _DIM_RE.match(stripped) or re.match(r"^(Set|Let|For\s+Each)\s+", stripped, re.I):
            has_vars = True
            break
        if re.match(r"^\w+\s*=", stripped) and not re.match(r"^(Sub|Function|Property|End|If|Do|For|While|Set|Let|Const|Dim|Public|Private|Option|Attribute)\b", stripped, re.IGNORECASE):
            has_vars = True
            break
        if re.match(r"^For\s+\w+\s*=", stripped, re.IGNORECASE):
            has_vars = True
            break

    if not has_vars:
        return []

    # Impact assessment: find undeclared variables
    undeclared = _find_undeclared_variables(lines)
    if project_index is not None:
        known_globals = project_index.visible_names_for(rel_path)
        undeclared = {var for var in undeclared if var.casefold() not in known_globals}
    impact = ""
    if undeclared:
        var_list = ", ".join(sorted(undeclared)[:10])
        impact = f" IMPACT: {len(undeclared)} undeclared variable(s) found ({var_list}) that will need Dim statements before Option Explicit can be safely added."

    return [VBAIssue(
        rule_id="OE001",
        severity="ERROR",
        module=rel_path,
        line_num=0,
        message="Option Explicit statement is missing. VBA implicitly creates variables upon first assignment, allowing typos to compile silently and cause runtime bugs. "
                f"ACTION: Add 'Option Explicit' at the absolute top of the module.{impact}",
    )]


def check_one_declaration_per_line(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD002: One variable declaration per line (commas in Dim are forbidden)."""
    issues = []
    logical_lines = _get_logical_lines(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if line.startswith("'") or line.lower().startswith("rem "):
            continue
        m = re.match(r"^(Dim|Private|Public|Static|ReDim)\s+(.+)$", line, re.IGNORECASE)
        if m:
            decl_body = m.group(2).strip()
            if re.match(r"^(Sub|Function|Property|Type|Enum|Const)\b", decl_body, re.IGNORECASE):
                continue
            if len(_split_top_level_commas(_strip_trailing_comment(decl_body))) > 1:
                issues.append(VBAIssue(
                    rule_id="SD002",
                    severity="STYLE",
                    module=rel_path,
                    line_num=i,
                    message="Multiple variable declarations on one line. Commas in Dim statements are forbidden to prevent typing misconceptions (e.g., in 'Dim a, b As Long', only 'b' is a Long; 'a' is a Variant). "
                            "ACTION: Declare each variable on a separate line.",
                ))
    return issues


def check_avoid_integer(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """PF004: Avoid Integer, Prefer Long."""
    issues = []
    logical_lines = _get_logical_lines(lines)
    for i, raw_line in logical_lines:
        line = _code_tokens(raw_line)
        if line.startswith("'") or line.lower().startswith("rem "):
            continue
        if _INTEGER_DECL_RE.search(line):
            issues.append(VBAIssue(
                rule_id="PF004",
                severity="WARNING",
                module=rel_path,
                line_num=i,
                message="Obsolete 'Integer' type usage. Integer (16-bit) is converted to Long (32-bit) during execution anyway and overflows easily on rows >32,767. "
                        "ACTION: Replace 'As Integer' with 'As Long' or 'As Double'.",
            ))
    return issues


def check_explicit_param_passing(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD005: All procedure arguments must explicitly declare ByVal or ByRef."""
    issues = []
    logical_lines = _statements(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if line.startswith("'") or line.lower().startswith("rem "):
            continue
        if _PROC_START_RE.match(line):
            params_str = _extract_param_list(line).strip()
            if params_str:
                for param in _split_top_level_commas(params_str):
                    param = param.strip()
                    if not param or re.match(r"^ParamArray\b", param, re.IGNORECASE):
                        continue
                    param = re.sub(r"^Optional\s+", "", param, flags=re.IGNORECASE)
                    p_lower = param.lower()
                    if not (p_lower.startswith("byval ") or p_lower.startswith("byref ")):
                        p_name = param.split()[0] if param.split() else param
                        issues.append(VBAIssue(
                            rule_id="SD005",
                            severity="STYLE",
                            module=rel_path,
                            line_num=i,
                            message=f"Missing parameter modifier: Argument '{p_name}' does not specify ByVal or ByRef, defaulting implicitly to ByRef (passing a mutable pointer). "
                                    f"ACTION: Add explicit 'ByVal' (if values shouldn't change) or 'ByRef' (if they should) before the parameter name.",
                        ))
    return issues


def check_explicit_access_modifiers(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD006: All procedures and module-level declarations must have explicit access modifiers."""
    issues = []
    in_proc = False
    
    logical_lines = _statements(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if line.startswith("'") or line.lower().startswith("rem ") or not line:
            continue
            
        if _PROC_START_RE.match(line):
            in_proc = True
            first_word = line.split()[0].lower()
            if first_word not in ("public", "private", "friend"):
                proc_name = _extract_proc_name(line)
                issues.append(VBAIssue(
                    rule_id="SD006",
                    severity="STYLE",
                    module=rel_path,
                    line_num=i,
                    message=f"Missing access modifier: Procedure '{proc_name}' does not specify Public or Private, defaulting implicitly to Public and polluting the namespace. "
                            f"ACTION: Add explicit 'Public' or 'Private' keyword before Sub/Function/Property.",
                ))
            continue
            
        if _PROC_END_RE.match(line):
            in_proc = False
            continue
            
        if not in_proc:
            if line.lower().startswith("dim "):
                issues.append(VBAIssue(
                    rule_id="SD006",
                    severity="STYLE",
                    module=rel_path,
                    line_num=i,
                    message="Missing access modifier: Module-level variable declaration lacks explicit 'Public' or 'Private' modifier. "
                            "ACTION: Replace 'Dim' with 'Private' or 'Public' (e.g., 'Private moduleVar As Long').",
                ))
            elif line.lower().startswith("const "):
                issues.append(VBAIssue(
                    rule_id="SD006",
                    severity="STYLE",
                    module=rel_path,
                    line_num=i,
                    message="Missing access modifier: Module-level constant lacks explicit 'Public' or 'Private' modifier. "
                            "ACTION: Add explicit 'Public' or 'Private' before Const keyword (e.g., 'Private Const c_MyConst = 1').",
                ))
    return issues


def check_line_length(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD010: Lines should not exceed 120 characters."""
    issues = []
    for i, raw_line in enumerate(lines, start=1):
        line = raw_line.rstrip()
        if len(line) > 120:
            issues.append(VBAIssue(
                rule_id="SD010",
                severity="STYLE",
                module=rel_path,
                line_num=i,
                message=f"Line exceeds maximum length ({len(line)} chars). Horizontal scrolling degrades code readability in VBE. "
                        f"ACTION: Use line continuation character ' _' to wrap statements onto multiple lines.",
            ))
    return issues


def check_no_call_keyword(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD014: Omit the Call keyword."""
    issues = []
    logical_lines = _statements(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if line.startswith("'") or line.lower().startswith("rem "):
            continue
        if _CALL_RE.match(line):
            issues.append(VBAIssue(
                rule_id="SD014",
                severity="STYLE",
                module=rel_path,
                line_num=i,
                message="Obsolete 'Call' keyword used. Procedure calls with Call require parentheses and add visual clutter. "
                        "ACTION: Remove 'Call' and parenthesis around arguments (e.g., change 'Call MySub(arg)' to 'MySub arg').",
            ))
    return issues


_SECRET_PATTERN = re.compile(
    r'\b(pwd|password|apikey|secret|api_key|token)\s*=\s*"[^"]+"',
    re.IGNORECASE,
)
_PATH_PATTERN = re.compile(
    r'("[a-zA-Z]:\\(?:[^"\\]+\\)*[^"\\]*")|("\\\\[a-zA-Z0-9_.-]+\\[^"]+")'
)
_TYPE_SUFFIX_DECL_RE = re.compile(
    r"^(?:Dim|Private|Public|Global|Static|ReDim|Const)\s+(.+)$",
    re.IGNORECASE,
)
_DECL_SUFFIX_IDENT_RE = re.compile(r"^(\w+)([%&@!#$^])")
_SELECTION_PATTERN = re.compile(
    r"\b(Selection|ActiveWindow|ActivePrinter)\b|\.(Select|Activate)\b",
    re.IGNORECASE,
)
_FD_PATTERN = re.compile(r"\bApplication\.FileDialog\b|\bFileDialog\b", re.IGNORECASE)
_REDIM_STMT_RE = re.compile(r"^ReDim\b", re.IGNORECASE)
_ON_ERROR_GOTO_HANDLER_RE = re.compile(r"^On\s+Error\s+GoTo\s+(?!(?:0|-1)\b)\w+", re.IGNORECASE)
_ON_ERROR_RESUME_RE = re.compile(r"^On\s+Error\s+Resume\s+Next\b", re.IGNORECASE)
_MODULE_LEVEL_PATTERNS = tuple(
    re.compile(pattern, re.IGNORECASE)
    for pattern in (
        r"^\s*$",
        r"^\s*'",
        r"^\s*Rem\b",
        r"^\s*Option\s+",
        r"^\s*(?:Public\s+|Private\s+|Global\s+)?(?:Dim|Const)\s+",
        r"^\s*(?:Public|Private|Global)\s+\w+",
        r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(?:Sub|Function|Property)\s+",
        r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Type|Enum)\s+",
        r"^\s*End\s+(?:Type|Enum)",
        r"^\s*(?:Public\s+|Private\s+)?Declare\s+",
        r"^\s*(?:Public\s+|Private\s+)?Event\s+",
        r"^\s*Implements\s+",
        r"^\s*Attribute\s+",
        r"^\s*#",
        r"^\s*Def(?:Bool|Byte|Int|Lng|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var|LngLng|LngPtr)\s+",
    )
)


def check_hardcoded_secrets(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SC001: Hardcoded passwords, credentials, or API keys."""
    issues = []
    for i, raw_line in enumerate(lines, start=1):
        line = _strip_trailing_comment(raw_line)
        if _SECRET_PATTERN.search(line):
            issues.append(VBAIssue(
                rule_id="SC001",
                severity="WARNING",
                module=rel_path,
                line_num=i,
                message="Possible hardcoded credential or secret detected. Storing raw passwords or API keys in code violates security compliance standards. ACTION: Move secrets to external configurations or environment variables.",
            ))
    return issues


def check_absolute_paths(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SC002: Hardcoded absolute file paths."""
    issues = []
    for i, raw_line in enumerate(lines, start=1):
        line = _strip_trailing_comment(raw_line)
        match = _PATH_PATTERN.search(line)
        if match:
            matched_path = match.group(0)
            if "Users" in matched_path or "Desktop" in matched_path or len(matched_path) > 15:
                issues.append(VBAIssue(
                    rule_id="SC002",
                    severity="WARNING",
                    module=rel_path,
                    line_num=i,
                    message=f"Hardcoded absolute local path detected ({matched_path}). This will cause runtime failures when run on other machines. ACTION: Use relative paths, 'ThisWorkbook.Path', or environment variables.",
                ))
    return issues


def check_type_suffixes(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """CL001: Obsolete type declaration suffixes."""
    issues = []
    for i, raw_line in _statements(lines):
        line = _code_tokens(raw_line)
        decl_match = _TYPE_SUFFIX_DECL_RE.match(line)
        if not decl_match:
            continue
        body = decl_match.group(1).strip()
        if re.match(r"^(?:Const|WithEvents|Preserve)\s+", body, re.IGNORECASE):
            body = re.sub(r"^(?:Const|WithEvents|Preserve)\s+", "", body, flags=re.IGNORECASE).strip()
        for part in _split_top_level_commas(body):
            item = part.strip()
            match = _DECL_SUFFIX_IDENT_RE.match(item)
            if match:
                char = match.group(2)
                issues.append(VBAIssue(
                    rule_id="CL001",
                    severity="STYLE",
                    module=rel_path,
                    line_num=i,
                    message=f"Obsolete type declaration suffix '{char}' used. VBA allows suffixes for legacy support, but explicit type declarations are preferred. ACTION: Declare the type using 'As <Type>' (e.g. change 'x{char}' to 'x As ...').",
                ))
                break
    return issues


def check_fragile_selection(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """CL002: Fragile selection/activation patterns."""
    issues = []
    for i, raw_line in enumerate(lines, start=1):
        if _SELECTION_PATTERN.search(_code_tokens(raw_line)):
            issues.append(VBAIssue(
                rule_id="CL002",
                severity="STYLE",
                module=rel_path,
                line_num=i,
                message="Fragile Excel Selection or Activation pattern used. Relying on active/selected objects makes macros slow, hard to debug, and prone to breaking when user focus shifts. ACTION: Reference ranges and sheets explicitly and avoid .Select or .Activate.",
            ))
    return issues


def check_silent_error_suppression(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SF001: Silent error suppression with On Error Resume Next."""
    issues = []
    stmts = _statements(lines)
    for idx, (i, raw_stmt) in enumerate(stmts):
        line = _code_tokens(raw_stmt)
        if _ON_ERROR_RESUME_RE.match(line):
            verified = False
            for offset in range(1, 6):
                next_idx = idx + offset
                if next_idx >= len(stmts):
                    break
                next_line = _code_tokens(stmts[next_idx][1])
                if _PROC_END_RE.match(next_line) or _PROC_START_RE.match(next_line):
                    break
                if re.match(r"^On\s+Error\s+", next_line, re.IGNORECASE):
                    verified = True
                    break
                if re.search(r"\bErr\b", next_line, re.IGNORECASE):
                    verified = True
                    break
            if not verified:
                issues.append(VBAIssue(
                    rule_id="SF001",
                    severity="WARNING",
                    module=rel_path,
                    line_num=i,
                    message="Silent error suppression detected without immediate handling. Using 'On Error Resume Next' without checking Err.Number or resetting via 'On Error GoTo 0' can mask critical errors and cause silent data corruption. ACTION: Add error checking or reset handling immediately after.",
                ))
    return issues


def check_unused_local_variables(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """DC001: Unused local variables in procedures."""
    issues = []
    in_proc = False
    proc_name = ""
    proc_decls: list[tuple[int, str]] = []
    proc_lines: list[tuple[int, str]] = []

    logical_lines = _statements(lines)

    def process_proc():
        if not proc_decls:
            return
        cleaned_chunks = []
        for _, text in proc_lines:
            text = _strip_trailing_comment(text)
            text = _STRING_LITERAL.sub('""', text)
            cleaned_chunks.append(text)
        proc_body_text = " ".join(cleaned_chunks)

        tokens = re.findall(r"\b\w+\b", proc_body_text, re.IGNORECASE)
        counts: dict[str, int] = {}
        for t in tokens:
            counts[t.lower()] = counts.get(t.lower(), 0) + 1

        for line_num, var in proc_decls:
            if counts.get(var.lower(), 0) <= 1:
                sig_line = proc_lines[0][1] if proc_lines else ""
                if re.search(rf"\b{re.escape(var)}\b", sig_line, re.IGNORECASE) and not re.search(rf"\bDim\s+{re.escape(var)}\b", sig_line, re.IGNORECASE):
                    continue
                issues.append(VBAIssue(
                    rule_id="DC001",
                    severity="WARNING",
                    module=rel_path,
                    line_num=line_num,
                    message=f"Unused local variable '{var}' declared in procedure '{proc_name}'. ACTION: Remove this declaration to clean up dead code.",
                ))

    for i, raw_line in logical_lines:
        line = raw_line.strip()

        if _PROC_START_RE.match(line):
            if in_proc:
                process_proc()
            in_proc = True
            proc_name = _extract_proc_name(line)
            proc_decls = []
            proc_lines = [(i, raw_line)]
            continue

        if _PROC_END_RE.match(line):
            if in_proc:
                proc_lines.append((i, raw_line))
                process_proc()
            in_proc = False
            proc_name = ""
            proc_decls = []
            proc_lines = []
            continue

        if in_proc:
            proc_lines.append((i, raw_line))
            if not _REDIM_STMT_RE.match(line):
                decls = _parse_vba_declarations(line)
                for var_name, _ in decls:
                    proc_decls.append((i, var_name))

    if in_proc:
        process_proc()

    return issues


def check_empty_procedures(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """DC002: Empty Sub/Function/Property procedures."""
    issues = []
    in_proc = False
    proc_name = ""
    proc_start_line = 0
    proc_body_lines = 0

    logical_lines = _statements(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if _PROC_START_RE.match(line):
            in_proc = True
            proc_name = _extract_proc_name(line)
            proc_start_line = i
            proc_body_lines = 0
            continue
        if _PROC_END_RE.match(line):
            if in_proc and proc_body_lines == 0:
                issues.append(VBAIssue(
                    rule_id="DC002",
                    severity="STYLE",
                    module=rel_path,
                    line_num=proc_start_line,
                    message=f"Empty procedure '{proc_name}' detected. Empty procedures occupy space without executing logic. ACTION: Implement the procedure or delete it if it is obsolete.",
                ))
            in_proc = False
            continue
        if in_proc:
            if line and not line.startswith("'") and not line.lower().startswith("rem "):
                if not _DIM_RE.match(line):
                    proc_body_lines += 1
    return issues


def check_consecutive_blank_lines(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD015: Multiple consecutive blank lines."""
    issues = []
    consecutive_blanks = 0
    for i, raw_line in enumerate(lines, start=1):
        line = raw_line.strip()
        if not line:
            consecutive_blanks += 1
            if consecutive_blanks >= 2:
                issues.append(VBAIssue(
                    rule_id="SD015",
                    severity="STYLE",
                    module=rel_path,
                    line_num=i,
                    message="Multiple consecutive blank lines detected. Excess whitespace increases vertical scrolling and clutter. ACTION: Collapse consecutive blank lines to a single blank line or run 'xlvba fmt'.",
                ))
        else:
            consecutive_blanks = 0
    return issues


def check_double_spacing(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """SD016: Double-spaced code blocks (alternating code and blank lines)."""
    issues = []
    logical_lines = _get_logical_lines(lines)
    in_proc = False
    proc_name = ""
    alt_sequence: list[int] = []
    last_was_blank = False

    for i, raw_line in logical_lines:
        line = raw_line.strip()
        
        if _PROC_START_RE.match(line):
            if in_proc and len(alt_sequence) >= 3:
                issues.append(VBAIssue(
                    rule_id="SD016",
                    severity="STYLE",
                    module=rel_path,
                    line_num=alt_sequence[0],
                    message=f"Double-spaced code block detected in procedure '{proc_name}'. Alternating blank lines after every line of code degrades readability. ACTION: Remove alternating blank lines or run 'xlvba fmt'.",
                ))
            in_proc = True
            proc_name = _extract_proc_name(line)
            alt_sequence = []
            last_was_blank = False
            continue

        if _PROC_END_RE.match(line):
            if in_proc and len(alt_sequence) >= 3:
                issues.append(VBAIssue(
                    rule_id="SD016",
                    severity="STYLE",
                    module=rel_path,
                    line_num=alt_sequence[0],
                    message=f"Double-spaced code block detected in procedure '{proc_name}'. Alternating blank lines after every line of code degrades readability. ACTION: Remove alternating blank lines or run 'xlvba fmt'.",
                ))
            in_proc = False
            proc_name = ""
            alt_sequence = []
            last_was_blank = False
            continue

        if in_proc:
            if line.startswith("#"):
                continue
            is_blank = not line
            if is_blank:
                if not last_was_blank:
                    alt_sequence.append(i)
                    last_was_blank = True
                else:
                    if len(alt_sequence) >= 3:
                        issues.append(VBAIssue(
                            rule_id="SD016",
                            severity="STYLE",
                            module=rel_path,
                            line_num=alt_sequence[0],
                            message=f"Double-spaced code block detected in procedure '{proc_name}'. Alternating blank lines after every line of code degrades readability. ACTION: Remove alternating blank lines or run 'xlvba fmt'.",
                        ))
                    alt_sequence = []
                    last_was_blank = True
            else:
                if last_was_blank:
                    last_was_blank = False
                else:
                    if len(alt_sequence) >= 3:
                        issues.append(VBAIssue(
                            rule_id="SD016",
                            severity="STYLE",
                            module=rel_path,
                            line_num=alt_sequence[0],
                            message=f"Double-spaced code block detected in procedure '{proc_name}'. Alternating blank lines after every line of code degrades readability. ACTION: Remove alternating blank lines or run 'xlvba fmt'.",
                        ))
                    alt_sequence = []
                    last_was_blank = False

    return issues


# ── Entry-point patterns for DC003 whitelist ──

_ENTRY_POINT_PATTERNS = [
    re.compile(r"^(Worksheet_|Workbook_|CommandButton\d*_|UserForm_)", re.IGNORECASE),
    re.compile(r"_Click$", re.IGNORECASE),
    re.compile(r"_Change$", re.IGNORECASE),
    re.compile(r"_Initialize$", re.IGNORECASE),
    re.compile(r"_Terminate$", re.IGNORECASE),
    re.compile(r"_Open$", re.IGNORECASE),
    re.compile(r"_Close$", re.IGNORECASE),
    re.compile(r"_BeforeClose$", re.IGNORECASE),
    re.compile(r"_BeforeSave$", re.IGNORECASE),
    re.compile(r"_Activate$", re.IGNORECASE),
    re.compile(r"_Deactivate$", re.IGNORECASE),
    re.compile(r"_SelectionChange$", re.IGNORECASE),
    re.compile(r"_BeforeDoubleClick$", re.IGNORECASE),
    re.compile(r"_BeforeRightClick$", re.IGNORECASE),
]

# Common entry-point names called via Application.Run
_ENTRY_POINT_NAMES = {
    "main", "auto_open", "auto_close", "onretrieve", "oncalculate",
    "onvalidate", "initialize", "cleanup", "setup", "teardown",
}


def _is_entry_point(proc_name: str) -> bool:
    """Check if a procedure name matches known entry-point patterns."""
    for pattern in _ENTRY_POINT_PATTERNS:
        if pattern.search(proc_name):
            return True
    return proc_name.lower() in _ENTRY_POINT_NAMES


def check_undeclared_variables(
    rel_path: str,
    lines: List[str],
    project_index: "VBAProjectIndex | None" = None,
) -> List[VBAIssue]:
    """UV001: Variables used but not declared (compile error with Option Explicit).

    Args:
        project_index: Project-level symbol context. When present, it supplies
                       names visible in this module according to VBA scope.
    """
    issues = []
    has_option_explicit = any(_OPTION_EXPLICIT_RE.match(line.strip()) for line in lines)

    # Only meaningful when Option Explicit is present
    if not has_option_explicit:
        return []

    undeclared_by_proc = _find_undeclared_variables_detailed(lines)
    known_globals = (
        project_index.visible_names_for(rel_path)
        if project_index is not None
        else set()
    )
    for proc_name, var_set in undeclared_by_proc.items():
        for var_name, line_num in sorted(var_set, key=lambda x: x[1]):
            # Skip variables known to be Public in other modules
            if var_name.casefold() in known_globals:
                continue
            issues.append(VBAIssue(
                rule_id="UV001",
                severity="ERROR",
                module=rel_path,
                line_num=line_num,
                message=f"Undeclared variable '{var_name}' used in procedure '{proc_name}'. "
                        f"With Option Explicit enabled, this will cause a compile error. "
                        f"ACTION: Add 'Dim {var_name} As <Type>' at the top of the procedure.",
            ))

    return issues


def check_error_handler(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """EH001: Public procedures should have an error handler."""
    issues = []
    in_proc = False
    proc_name = ""
    proc_start_line = 0
    is_public = False
    has_error_handler = False

    logical_lines = _statements(lines)

    for i, raw_line in logical_lines:
        line = raw_line.strip()

        if _PROC_START_RE.match(line):
            # Check previous proc
            if in_proc and is_public and not has_error_handler:
                issues.append(VBAIssue(
                    rule_id="EH001",
                    severity="WARNING",
                    module=rel_path,
                    line_num=proc_start_line,
                    message=f"Public procedure '{proc_name}' has no error handler. "
                            f"Unhandled errors in COM automation become modal dialogs that hang headless sessions. "
                            f"ACTION: Add 'On Error GoTo ErrHandler' at the top and an error handler block at the bottom.",
                ))


            in_proc = True
            proc_name = _extract_proc_name(line)
            proc_start_line = i
            first_word = line.split()[0].lower()
            is_public = first_word not in ("private", "friend")
            has_error_handler = False
            continue

        if _PROC_END_RE.match(line):
            if in_proc and is_public and not has_error_handler:
                issues.append(VBAIssue(
                    rule_id="EH001",
                    severity="WARNING",
                    module=rel_path,
                    line_num=proc_start_line,
                    message=f"Public procedure '{proc_name}' has no error handler. "
                            f"Unhandled errors in COM automation become modal dialogs that hang headless sessions. "
                            f"ACTION: Add 'On Error GoTo ErrHandler' at the top and an error handler block at the bottom.",
                ))
            in_proc = False
            continue

        if in_proc:
            if _ON_ERROR_GOTO_HANDLER_RE.match(line):
                has_error_handler = True
            elif _ON_ERROR_RESUME_RE.match(line):
                has_error_handler = True

    if in_proc and is_public and not has_error_handler:
        issues.append(VBAIssue(
            rule_id="EH001",
            severity="WARNING",
            module=rel_path,
            line_num=proc_start_line,
            message=f"Public procedure '{proc_name}' has no error handler. "
                    f"Unhandled errors in COM automation become modal dialogs that hang headless sessions. "
                    f"ACTION: Add 'On Error GoTo ErrHandler' at the top and an error handler block at the bottom.",
        ))

    return issues


def check_filedialog_guard(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """FD001: FileDialog usage without UserControl guard."""
    issues = []

    for i in _unguarded_ui_calls(lines, _FD_PATTERN):
        issues.append(VBAIssue(
            rule_id="FD001",
            severity="WARNING",
            module=rel_path,
            line_num=i,
            message="Application.FileDialog call without UserControl guard. "
                    "File dialogs freeze headless COM automation because there is no desktop user to interact. "
                    "ACTION: Add 'If Not Application.UserControl Then Exit Sub' before this line.",
        ))
    return issues


def check_reserved_keywords(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """RK001: Declaring reserved keywords as variable/parameter names."""
    issues = []
    logical_lines = _statements(lines)
    for i, raw_line in logical_lines:
        line = raw_line.strip()
        if line.startswith("'") or line.lower().startswith("rem "):
            continue
        # Extract variables from Dim/Private/Public etc
        for var_name, _ in _parse_vba_declarations(line):
            if var_name.lower() in VBA_RESERVED:
                issues.append(VBAIssue(
                    rule_id="RK001",
                    severity="ERROR",
                    module=rel_path,
                    line_num=i,
                    message=f"Reserved keyword '{var_name}' used as variable name in declaration. VBA reserved keywords cannot be declared as variables.",
                ))

        # Check procedure parameter names
        m = _PROC_START_RE.match(line)
        if m:
            args_str = _extract_param_list(line)
            if args_str:
                for arg in _split_top_level_commas(args_str):
                    arg = arg.strip()
                    if not arg:
                        continue
                    arg_clean = re.sub(r"^\s*(?:ByVal\s+|ByRef\s+|Optional\s+|ParamArray\s+)+", "", arg, flags=re.IGNORECASE).strip()
                    parts = arg_clean.split()
                    if parts:
                        param_name = parts[0].rstrip("()").strip()
                        if param_name.lower() in VBA_RESERVED:
                            issues.append(VBAIssue(
                                rule_id="RK001",
                                severity="ERROR",
                                module=rel_path,
                                line_num=i,
                                message=f"Reserved keyword '{param_name}' used as parameter name. VBA reserved keywords cannot be used as procedure arguments.",
                            ))
    return issues


def check_invalid_outside_procedure(rel_path: str, lines: List[str]) -> List[VBAIssue]:
    """IP001: Executable statements outside any Sub/Function/Property."""
    issues = []
    logical_lines = _statements(lines)
    in_procedure = False
    in_type_or_enum = False

    for i, raw_line in logical_lines:
        stripped = raw_line.strip()

        # Track procedure boundaries
        if _PROC_START_RE.match(stripped):
            in_procedure = True
            continue
        if _PROC_END_RE.match(stripped):
            in_procedure = False
            continue

        # Track Type/Enum blocks
        if re.match(
            r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Type|Enum)\s+", stripped, re.IGNORECASE
        ):
            in_type_or_enum = True
            continue
        if re.match(r"^\s*End\s+(?:Type|Enum)", stripped, re.IGNORECASE):
            in_type_or_enum = False
            continue

        if in_procedure or in_type_or_enum:
            continue

        if not stripped:
            continue

        if not any(pattern.match(stripped) for pattern in _MODULE_LEVEL_PATTERNS):
            issues.append(
                VBAIssue(
                    rule_id="IP001",
                    severity="ERROR",
                    module=rel_path,
                    line_num=i,
                    message=f"Executable statement outside procedure (Invalid outside procedure): '{stripped[:60]}'",
                )
            )

    return issues


def check_class_members(
    rel_path: str,
    lines: List[str],
    class_registry: dict[str, set[str]] | None = None,
) -> List[VBAIssue]:
    """SM001/SM002: Class member validation."""
    if not class_registry:
        return []

    issues = []
    # VBA declarations are visible throughout their procedure. Index the
    # declarations before checking references, including module-level fields.
    statements = _statements(lines)
    types_by_scope: dict[int, dict[str, str]] = {0: {}}
    scope = 0
    for number, statement in statements:
        line = _code_tokens(statement)
        if _PROC_START_RE.match(line):
            scope = number
            types_by_scope[scope] = {}
            for param in re.finditer(r"\b(\w+)(?:\(\))?\s+As\s+(\w+)\b", line, re.I):
                types_by_scope[scope][param[1].casefold()] = param[2].casefold()
            for name in _procedure_parameters(statement):
                types_by_scope[scope].setdefault(name.casefold(), "")
        elif _PROC_END_RE.match(line):
            scope = 0
        else:
            for name, type_name in _parse_vba_declarations(line):
                types_by_scope[scope][name.casefold()] = (type_name or "").casefold()

    scope = 0
    in_on_error_resume = False
    for i, statement in statements:
        line = _code_tokens(statement)
        if _PROC_START_RE.match(line):
            scope = i
            in_on_error_resume = False
            continue
        if _PROC_END_RE.match(line):
            scope = 0
            continue
        if not scope:
            continue
        if re.match(r"On\s+Error\b", line, re.IGNORECASE):
            in_on_error_resume = bool(re.match(r"On\s+Error\s+Resume\s+Next\b", line, re.I))

        for m in re.finditer(r"(?<!\.)\b(\w+)\.(\w+)\b", line):
            obj_name = m.group(1).lower()
            member_name = m.group(2).lower()

            # Skip built-ins
            skip = {"sheets", "thisworkbook", "activeworkbook", "application", "err", "debug", "excel"}
            if obj_name in skip:
                continue

            cls_name = types_by_scope[scope].get(obj_name, types_by_scope[0].get(obj_name))
            if cls_name in class_registry:
                cls_members = class_registry[cls_name]
                if member_name not in cls_members:
                    if in_on_error_resume:
                        issues.append(VBAIssue(
                            rule_id="SM002",
                            severity="ERROR",
                            module=rel_path,
                            line_num=i,
                            message=f"On Error Resume Next does NOT protect against compile errors. '{m.group(1)}.{m.group(2)}' will fail at compile time because '{m.group(2)}' is not a member of class '{cls_name}'.",
                        ))
                    else:
                        issues.append(VBAIssue(
                            rule_id="SM001",
                            severity="ERROR",
                            module=rel_path,
                            line_num=i,
                            message=f"Invalid member call '{m.group(1)}.{m.group(2)}'. Member '{m.group(2)}' is not defined in class '{cls_name}'.",
                        ))

    return issues


# ── Rule Registry ──

ALL_RULES: dict[str, Callable] = {
    "DS001": check_dim_after_exec,
    "CS001": check_const_after_exec,
    "LC001": check_line_continuation,
    "SB001": check_unbalanced_blocks,
    "PF001": check_msgbox,
    "PF002": check_implicit_variant,
    "PF003": check_active_refs,
    "OE001": check_option_explicit,
    "UV001": check_undeclared_variables,
    "DV001": check_duplicate_declarations,
    "BK001": check_block_declarations,
    "SD002": check_one_declaration_per_line,
    "PF004": check_avoid_integer,
    "SD005": check_explicit_param_passing,
    "SD006": check_explicit_access_modifiers,
    "SD010": check_line_length,
    "SD014": check_no_call_keyword,
    "SC001": check_hardcoded_secrets,
    "SC002": check_absolute_paths,
    "CL001": check_type_suffixes,
    "CL002": check_fragile_selection,
    "SF001": check_silent_error_suppression,
    "EH001": check_error_handler,
    "FD001": check_filedialog_guard,
    "DC001": check_unused_local_variables,
    "DC002": check_empty_procedures,
    "SD015": check_consecutive_blank_lines,
    "SD016": check_double_spacing,
    "RK001": check_reserved_keywords,
    "IP001": check_invalid_outside_procedure,
    "SM001": check_class_members,
}

# Project-level, compile, and secondary member findings are emitted outside
# the one-file rule loop but remain valid public rule filters.
ALL_RULE_IDS = frozenset((*ALL_RULES, "DP001", "DC003", "CT001", "SM002"))


def run_all_rules(
    rel_path: str,
    lines: List[str],
    disabled_rules: List[str] | None = None,
    project_index: "VBAProjectIndex | None" = None,
) -> List[VBAIssue]:
    """Run all enabled rules against a file's lines.

    Args:
        project_index: Immutable project-level symbol context used by rules
                       that resolve names across modules.
    """
    lines = _ModuleLines(lines)
    disabled = {rule.strip().upper() for rule in (disabled_rules or ())}
    issues = []
    for rule_id, check_fn in ALL_RULES.items():
        if rule_id in disabled and (rule_id != "SM001" or "SM002" in disabled):
            continue
        # UV001 and OE001 use cross-module context when available
        if rule_id in ("UV001", "OE001") and project_index is not None:
            issues.extend(
                check_fn(
                    rel_path,
                    lines,
                    project_index=project_index,
                )
            )
        elif rule_id == "SM001":
            registry = project_index.class_registry_for(rel_path) if project_index else None
            issues.extend(issue for issue in check_fn(rel_path, lines, registry) if issue.rule_id not in disabled)
        else:
            issues.extend(check_fn(rel_path, lines))

    # Map line numbers to containing procedures using split statements so
    # single-line `Sub Foo(): x = 1: End Sub` resets procedure scope accurately.
    proc_map: dict[int, str | None] = {}
    current_proc: str | None = None
    for line_num, statement in _statements(lines):
        if _PROC_START_RE.match(statement):
            current_proc = _extract_proc_name(statement)
            proc_map[line_num] = current_proc
        elif _PROC_END_RE.match(statement):
            proc_map.setdefault(line_num, current_proc)
            current_proc = None
        elif current_proc is not None:
            proc_map.setdefault(line_num, current_proc)
    # Fill intermediate physical lines (blank/comment/continuation lines) inside procedures
    filled_proc: str | None = None
    last_proc_line: dict[int, str | None] = {}
    for line_num, statement in _statements(lines):
        if _PROC_START_RE.match(statement):
            filled_proc = _extract_proc_name(statement)
        last_proc_line[line_num] = filled_proc
        if _PROC_END_RE.match(statement):
            filled_proc = None
    active: str | None = None
    for i in range(1, len(lines) + 1):
        if i in proc_map:
            active = last_proc_line.get(i)
        else:
            proc_map[i] = active

    # Attach procedure context to issues
    for issue in issues:
        if issue.line_num and issue.line_num in proc_map:
            issue.procedure = proc_map[issue.line_num]

    return issues


# ── Helpers ──

def _extract_proc_name(line: str) -> str:
    """Extract procedure name from a Sub/Function declaration line."""
    match = _PROC_START_RE.match(line)
    return match.group("name") if match else ""


_STRING_LITERAL = re.compile(r'"(?:""|[^"])*"')


def _code_tokens(line: str) -> str:
    """Keep operators and identifiers while hiding quoted text and comments."""
    return _STRING_LITERAL.sub('""', _strip_trailing_comment(line)).strip()


def _statements(lines):
    if isinstance(lines, _ModuleLines):
        return lines.statements
    return list(_iter_statements(_get_logical_lines(lines)))


def _iter_statements(logical):
    for line_num, line in logical:
        for statement in _split_colon_statements(line):
            if statement.strip():
                yield line_num, statement.strip()


def _inside_string(line: str) -> bool:
    """Check if the trailing underscore is inside a string literal.

    VBA uses doubled quotes ("") as escape sequences inside strings,
    so we skip over "" pairs rather than toggling in/out twice.
    """
    in_string = False
    i = 0
    while i < len(line):
        if line[i] == '"':
            if in_string:
                # Check for escaped quote ("")
                if i + 1 < len(line) and line[i + 1] == '"':
                    i += 2  # Skip the escaped pair
                    continue
                in_string = False
            else:
                in_string = True
        i += 1
    return in_string


def _strip_trailing_comment(line: str) -> str:
    """Strip comment at the end of a line, respecting string literals."""
    in_string = False
    i = 0
    while i < len(line):
        if line[i] == '"':
            if in_string and i + 1 < len(line) and line[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif line[i] == "'" and not in_string:
            return line[:i].rstrip()
        elif (not in_string and line[i:i+3].lower() == "rem"
                and (i == 0 or line[i - 1].isspace() or line[i - 1] == ":")
                and (i + 3 == len(line) or line[i + 3].isspace() or line[i + 3] == ":")):
            return line[:i].rstrip()
        i += 1
    return line.rstrip()




def _find_undeclared_variables(lines: List[str]) -> set[str]:
    """Find variables used but not declared across all procedures.

    Returns a set of undeclared variable names.
    """
    all_undeclared = set()
    detailed = _find_undeclared_variables_detailed(lines)
    for proc_name, var_set in detailed.items():
        for var_name, _ in var_set:
            all_undeclared.add(var_name)
    return all_undeclared


def _find_undeclared_variables_detailed(lines: List[str]) -> dict[str, set[tuple[str, int]]]:
    """Find undeclared variables per procedure.

    Returns dict of proc_name -> set of (var_name, first_line_num).
    """
    statements = _statements(lines)
    module_names: set[str] = set()
    procedure = None
    for _, statement in statements:
        if _PROC_START_RE.match(statement):
            procedure = statement
        elif _PROC_END_RE.match(statement):
            procedure = None
        elif procedure is None:
            module_names.update(name.casefold() for name, _ in _parse_vba_declarations(statement))

    result: dict[str, set[tuple[str, int]]] = {}
    declared = set()
    used: dict[str, tuple[str, int]] = {}

    def finish():
        if procedure:
            missing = {location for key, location in used.items() if key not in declared}
            if missing:
                result.setdefault(procedure, set()).update(missing)

    procedure = None
    for number, statement in statements:
        start = _PROC_START_RE.match(statement)
        if start:
            finish()
            procedure = start.group("name")
            declared = module_names.union(name.casefold() for name in _procedure_parameters(statement))
            if start.group("kind").casefold() != "sub":
                declared.add(procedure.casefold())
            used = {}
        elif _PROC_END_RE.match(statement):
            finish()
            procedure = None
        elif procedure:
            if _REDIM_STMT_RE.match(statement):
                for var_name, _ in _parse_vba_declarations(statement):
                    key = var_name.casefold()
                    if key not in VBA_RESERVED and key not in _VBA_BUILTINS:
                        used.setdefault(key, (var_name, number))
                continue
            declarations = _parse_vba_declarations(statement)
            if declarations:
                declared.update(name.casefold() for name, _ in declarations)
                continue
            match = re.match(
                r"^(?:(?:Set|Let)\s+)?(\w+)\s*=|^For\s+(?:Each\s+)?(\w+)\s*(?:=|\s+In\b)",
                statement, re.IGNORECASE,
            )
            if match:
                name = match.group(1) or match.group(2)
                key = name.casefold()
                if key not in VBA_RESERVED and key not in _VBA_BUILTINS:
                    used.setdefault(key, (name, number))
    finish()
    return result


_STATEMENT_TOKEN = re.compile(r'"(?:""|[^"])*"|\[[^\]]*\]|#[^#"\n]*#|:(?!=)')


def _split_colon_statements(line: str) -> list[str]:
    """Split a VBA line by colon statement separators, respecting string literals.

    In VBA, ':' separates multiple statements on one line, but colons
    inside string literals are not separators.
    """
    # Consume whole literals before looking for a separator. This preserves
    # date/time literals, bracketed names and VBA named arguments (name:=...).
    parts = []
    start = 0
    code = _strip_trailing_comment(line)
    for match in _STATEMENT_TOKEN.finditer(code):
        if match.group() == ":":
            parts.append(code[start:match.start()])
            start = match.end()
    if start < len(code):
        parts.append(code[start:])
    return parts
