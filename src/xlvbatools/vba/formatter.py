"""
VBA Code Formatter
====================
Non-destructive VBA code formatter that normalizes indentation, blank lines,
and comment alignment. Preserves all logic -- only whitespace changes.

Usage:
    from xlvbatools.vba.formatter import format_vba, format_file

    formatted = format_vba(source_code)
    format_file("vba_source/modules/modMain.bas", dry_run=False)
"""

import logging
import os
import re
import tempfile

from xlvbatools.analysis.rules import _split_colon_statements, _strip_trailing_comment
from xlvbatools.vba._io import read_vba_text
from xlvbatools.vba.constants import VBE_ATTRIBUTE_RE, designer_preamble_length

logger = logging.getLogger(__name__)

# Patterns that increase indent (next line)
_INDENT_INCREASE = re.compile(
    r"^(Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(Get|Let|Set))\s+",
    re.IGNORECASE,
)
_IF_START = re.compile(r"^If\b", re.IGNORECASE)
_IF_THEN_BLOCK = re.compile(r"^If\b.*\bThen\s*$", re.IGNORECASE)
_THEN_END = re.compile(r"\bThen\s*$", re.IGNORECASE)
_ELSE = re.compile(r"^(Else|ElseIf)\b", re.IGNORECASE)
_SELECT_CASE = re.compile(r"^Select\s+Case\b", re.IGNORECASE)
_CASE = re.compile(r"^Case\b", re.IGNORECASE)
_FOR_LOOP = re.compile(r"^For\s+", re.IGNORECASE)
_DO_LOOP = re.compile(r"^Do\b", re.IGNORECASE)
_WHILE_LOOP = re.compile(r"^While\b", re.IGNORECASE)
_WITH_BLOCK = re.compile(r"^With\b", re.IGNORECASE)
_TYPE_BLOCK = re.compile(r"^(Public\s+|Private\s+)?Type\s+", re.IGNORECASE)
_ENUM_BLOCK = re.compile(r"^(Public\s+|Private\s+)?Enum\s+", re.IGNORECASE)
_PROC_END = re.compile(r"^End\s+(Sub|Function|Property)\b", re.IGNORECASE)

# Patterns that decrease indent (current line)
_INDENT_DECREASE = re.compile(
    r"^(End\s+(Sub|Function|Property|If|Select|With|Type|Enum)|"
    r"Next\b|Loop\b|Wend\b)",
    re.IGNORECASE,
)


def _line_indent_delta(code_line: str) -> int:
    """Compute net indent change from statements on one non-continuation line."""
    statements = [s.strip() for s in _split_colon_statements(code_line) if s.strip()]
    if len(statements) <= 1:
        stmt = statements[0] if statements else code_line
        if (
            _INDENT_INCREASE.match(stmt)
            or _IF_THEN_BLOCK.match(stmt)
            or _SELECT_CASE.match(stmt)
            or _FOR_LOOP.match(stmt)
            or _DO_LOOP.match(stmt)
            or _WHILE_LOOP.match(stmt)
            or _WITH_BLOCK.match(stmt)
            or _TYPE_BLOCK.match(stmt)
            or _ENUM_BLOCK.match(stmt)
        ):
            return 1
        return 0
    delta = 0
    for idx, stmt in enumerate(statements):
        if (
            _INDENT_INCREASE.match(stmt)
            or _IF_THEN_BLOCK.match(stmt)
            or _SELECT_CASE.match(stmt)
            or _FOR_LOOP.match(stmt)
            or _DO_LOOP.match(stmt)
            or _WHILE_LOOP.match(stmt)
            or _WITH_BLOCK.match(stmt)
            or _TYPE_BLOCK.match(stmt)
            or _ENUM_BLOCK.match(stmt)
        ):
            delta += 1
        elif idx > 0 and _INDENT_DECREASE.match(stmt):
            delta -= 1
    return delta

def format_vba(source: str, indent_size: int = 4) -> str:
    """
    Format VBA source code with consistent indentation.

    Parameters
    ----------
    source : str
        Raw VBA source code.
    indent_size : int
        Number of spaces per indent level (default 4).

    Returns
    -------
    str
        Formatted VBA source code.
    """
    if indent_size < 0:
        raise ValueError("indent_size must be non-negative")
    indent_str = " " * indent_size
    normalized = source.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized.split("\n")
    header_end = designer_preamble_length(lines)
    output = lines[:header_end]
    indent_level = 0
    prev_blank = False
    in_if_continuation = False

    for raw_line in lines[header_end:]:
        line = raw_line.rstrip()
        stripped = line.strip()

        # Preserve blank lines (but collapse multiple blanks to one)
        if not stripped:
            if not prev_blank:
                output.append("")
                prev_blank = True
            continue
        prev_blank = False

        # VBE header lines: preserve as-is
        if VBE_ATTRIBUTE_RE.match(stripped):
            output.append(line)
            continue

        code = _strip_trailing_comment(stripped)
        continues = code.endswith(" _") or code == "_"

        if in_if_continuation:
            output.append((indent_str * (indent_level + 1)) + stripped)
            if not continues:
                in_if_continuation = False
                if _THEN_END.search(code):
                    indent_level += 1
            continue

        # Check for indent decrease BEFORE applying indent
        if _INDENT_DECREASE.match(stripped):
            indent_level = max(0, indent_level - 1)

        # Else/ElseIf: decrease one level temporarily
        if _ELSE.match(stripped):
            indent_level = max(0, indent_level - 1)

        # Case: align with Select (one less than body)
        if _CASE.match(stripped) and not _SELECT_CASE.match(stripped):
            current_indent = max(0, indent_level - 1)
        else:
            current_indent = indent_level

        output.append((indent_str * current_indent) + stripped)

        if continues and (_IF_START.match(code) or _ELSE.match(code)):
            in_if_continuation = True
            continue

        # Check for indent increase AFTER applying indent
        indent_level = max(0, indent_level + _line_indent_delta(code))

        # Else/ElseIf: restore indent for body
        if _ELSE.match(stripped):
            indent_level += 1

        # Track proc exit
        if _PROC_END.match(stripped) or any(
            _PROC_END.match(stmt.strip()) for stmt in _split_colon_statements(code)[1:]
        ):
            indent_level = 0

    # Ensure trailing newline
    result = "\n".join(output)
    if not result.endswith("\n"):
        result += "\n"
    return result


def format_file(
    filepath: str,
    dry_run: bool = False,
    indent_size: int = 4,
) -> dict:
    """
    Format a VBA source file in place.

    Parameters
    ----------
    filepath : str
        Path to the .bas or .cls file.
    dry_run : bool
        If True, return the diff without modifying the file.
    indent_size : int
        Spaces per indent level.

    Returns
    -------
    dict
        Keys: changed (bool), lines_changed (int), diff (str if dry_run)
    """
    import difflib

    original = read_vba_text(filepath)

    formatted = format_vba(original, indent_size=indent_size)

    if original == formatted:
        return {"changed": False, "lines_changed": 0}

    orig_lines = original.splitlines(keepends=True)
    fmt_lines = formatted.splitlines(keepends=True)

    diff_lines = list(difflib.unified_diff(
        orig_lines, fmt_lines,
        fromfile=os.path.basename(filepath),
        tofile=os.path.basename(filepath) + " (formatted)",
    ))
    lines_changed = sum(
        1
        for line in diff_lines
        if line.startswith("+") and not line.startswith("+++")
    )

    if dry_run:
        return {
            "changed": True,
            "lines_changed": lines_changed,
            "diff": "".join(diff_lines),
        }

    parent = os.path.dirname(os.path.abspath(filepath))
    fd, temp_path = tempfile.mkstemp(prefix=".xlvba-fmt-", dir=parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\r\n") as f:
            f.write(formatted)
            f.flush()
            os.fsync(f.fileno())
        os.replace(temp_path, filepath)
    except BaseException:
        try:
            os.unlink(temp_path)
        except OSError:
            pass
        raise

    logger.info(f"Formatted: {filepath} ({lines_changed} lines changed)")
    return {"changed": True, "lines_changed": lines_changed}


def format_directory(
    source_dir: str,
    dry_run: bool = False,
    indent_size: int = 4,
    extensions: tuple = (".bas", ".cls", ".frm"),
) -> list[dict]:
    """Format all VBA files in a directory."""
    lowered_exts = tuple(ext.casefold() for ext in extensions)
    results = []
    for root, dirs, files in os.walk(source_dir):
        dirs.sort()
        for fname in sorted(files):
            if not fname.casefold().endswith(lowered_exts):
                continue
            filepath = os.path.join(root, fname)
            result = format_file(filepath, dry_run=dry_run, indent_size=indent_size)
            result["file"] = os.path.relpath(filepath, source_dir)
            results.append(result)
    return results
