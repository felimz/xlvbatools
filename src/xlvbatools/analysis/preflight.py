"""
VBA Preflight Static Analysis
===============================
Top-level API for running static analysis on VBA source files or workbooks.

This is an internal backend. Public callers use ``Project.lint_source`` or
``Project.lint_workbook``.
"""

import gc
import logging
import os
from typing import List

from xlvbatools.vba.constants import designer_preamble_length
from xlvbatools.analysis.issue import VBAIssue
from xlvbatools.analysis.project_context import (
    VBAModuleSource,
    lint_project_modules,
    module_kind_from_path,
)

logger = logging.getLogger(__name__)


def lint_files(
    source_dir: str,
    disabled_rules: List[str] | None = None,
    extensions: tuple = (".bas", ".cls", ".frm"),
) -> List[VBAIssue]:
    """
    Run static analysis on extracted VBA source files (no COM needed).

    Parameters
    ----------
    source_dir : str
        Path to the vba_source/ directory.
    disabled_rules : list of str, optional
        Rule IDs to skip (e.g. ["PF001", "PF003"]).
    extensions : tuple
        File extensions to check.

    Returns
    -------
    list of VBAIssue
        All issues found, sorted by file then line number.
    """
    source_path = os.path.abspath(source_dir)
    normalized_extensions = tuple(ext.lower() for ext in extensions)
    is_single_file = os.path.isfile(source_path)
    if is_single_file:
        if not source_path.lower().endswith(normalized_extensions):
            raise ValueError(
                "Source file must have a supported VBA extension: "
                + ", ".join(normalized_extensions)
            )
        src_dir = os.path.dirname(source_path)
        source_groups = [(src_dir, [os.path.basename(source_path)])]
    elif os.path.isdir(source_path):
        src_dir = source_path
        source_groups = [
            (root, sorted(files)) for root, _, files in os.walk(src_dir)
        ]
    else:
        raise FileNotFoundError(
            f"Source target not found (expected a directory or VBA source file): "
            f"{source_path}"
        )

    modules = []
    for root, files in source_groups:
        for fname in files:
            if not fname.lower().endswith(normalized_extensions):
                continue
            filepath = os.path.join(root, fname)
            rel_path = os.path.relpath(filepath, src_dir)
            file_lines = _code_lines_for_lint(filepath, _read_file_lines(filepath))
            modules.append(
                VBAModuleSource.create(
                    name=os.path.splitext(fname)[0],
                    rel_path=rel_path,
                    module_kind=module_kind_from_path(rel_path),
                    lines=file_lines,
                )
            )

    modules.sort(key=lambda module: module.rel_path.casefold())
    disabled = {rule.strip().upper() for rule in (disabled_rules or ())}
    all_issues, _ = lint_project_modules(modules, sorted(disabled) if disabled_rules is not None else None)

    if not is_single_file and "DC003" not in disabled:
        all_issues.extend(_unused_procedures(modules))

    all_issues.sort(key=lambda i: (i.module, i.line_num))
    return all_issues


def _unused_procedures(modules: list[VBAModuleSource]) -> list[VBAIssue]:
    from xlvbatools.vba.dependency import _module_call_graph
    from xlvbatools.analysis.rules import _is_entry_point

    graph = _module_call_graph(modules)
    called = {target for _, target in graph.edges}
    by_name = {module.name: module for module in modules}
    issues = []
    for qname, proc in graph.procedures.items():
        module = by_name[proc.module]
        if qname in called or _is_entry_point(proc.name):
            continue
        if proc.access.casefold() == "private":
            issues.append(VBAIssue(
                rule_id="DC003", severity="WARNING", module=module.rel_path,
                line_num=proc.line_num, procedure=proc.name,
                message=f"No static calls found to private procedure '{proc.name}' in module '{proc.module}'. Check event bindings and dynamic callers before removal.",
            ))
    return issues


def lint_workbook(
    workbook_path: str,
    disabled_rules: List[str] | None = None,
    compile_test: bool = True,
    *,
    _session=None,
) -> List[VBAIssue]:
    """
    Run static analysis on a live workbook via COM.

    Extracts VBA code directly from the workbook's VBProject and runs
    all rules. Optionally triggers VBE compile test for syntax errors.

    Parameters
    ----------
    workbook_path : str
        Path to the .xlsm workbook.
    disabled_rules : list of str, optional
        Rule IDs to skip.
    compile_test : bool
        Whether to also run VBE compile test (default True).

    Returns
    -------
    list of VBAIssue
    """
    from xlvbatools.core.session import ExcelSession
    from xlvbatools.vba.manifest import get_type_info

    wb_path = os.path.abspath(workbook_path)
    all_issues = []

    from contextlib import nullcontext
    disabled = {rule.strip().upper() for rule in (disabled_rules or ())}
    compile_test = compile_test and "CT001" not in disabled
    session_context = (
        nullcontext(_session) if _session is not None
        else ExcelSession(
            wb_path,
            visible=False,
            save_on_exit=False,
            read_only=True,
            allow_workbook_events=False,
            allow_macro_execution=compile_test,
        )
    )
    with session_context as session:
        # Acquire every component first.  Name resolution is project-scoped, so
        # rules must not run while the COM collection is still being streamed.
        modules = []
        vb_project = None
        comp = None
        cm = None
        try:
            vb_project = session.vb_project
            for comp in vb_project.VBComponents:
                name = comp.Name
                type_info = get_type_info(comp.Type)

                cm = comp.CodeModule
                if cm.CountOfLines == 0:
                    lines: list[str] = []
                else:
                    code = cm.Lines(1, cm.CountOfLines)
                    lines = code.split("\r\n") if "\r\n" in code else code.split("\n")
                rel_path = f"{type_info['dir']}/{name}{type_info['ext']}"
                modules.append(
                    VBAModuleSource.create(
                        name=name,
                        rel_path=rel_path,
                        module_kind=type_info["name"],
                        lines=lines,
                    )
                )
        finally:
            cm = None
            comp = None
            vb_project = None
            gc.collect()

        modules.sort(key=lambda module: module.rel_path.casefold())
        project_issues, _ = lint_project_modules(
            modules, sorted(disabled) if disabled_rules is not None else None,
        )
        all_issues.extend(project_issues)

        # Optional compile test
        if compile_test:
            result = session.compile_test()
            if not result["success"]:
                raw_errors = result.get("errors") or []
                if not raw_errors:
                    all_issues.append(VBAIssue(
                        rule_id="CT001",
                        severity="ERROR",
                        module=result.get("error_module") or "unknown",
                        line_num=result.get("error_line", 0),
                        message="Compile error: VBE compile check failed without detailed errors",
                    ))
                for err in raw_errors:
                    if isinstance(err, dict):
                        detail = err.get("message", err.get("text", str(err)))
                    else:
                        detail = str(err)
                    all_issues.append(VBAIssue(
                        rule_id="CT001",
                        severity="ERROR",
                        module=result.get("error_module") or "unknown",
                        line_num=result.get("error_line", 0),
                        message=f"Compile error: {detail}",
                    ))

        if "DC003" not in disabled:
            all_issues.extend(_unused_procedures(modules))

    all_issues.sort(key=lambda i: (i.module, i.line_num))
    return all_issues


def print_report(issues: List[VBAIssue]) -> str:
    """Format issues as a human-readable report string."""
    if not issues:
        return "PASS: No issues found"

    errors = [i for i in issues if i.severity == "ERROR"]
    warnings = [i for i in issues if i.severity == "WARNING"]
    styles = [i for i in issues if i.severity == "STYLE"]

    lines = []
    for issue in issues:
        lines.append(str(issue))

    style_suffix = f", {len(styles)} style" if styles else ""
    if errors:
        lines.append(f"\nFAIL: {len(errors)} errors, {len(warnings)} warnings{style_suffix}")
    else:
        lines.append(f"\nPASS: {len(warnings)} warnings{style_suffix}")

    return "\n".join(lines)


def _read_file_lines(filepath: str) -> list[str]:
    """Read a file's lines, handling encoding gracefully."""
    from xlvbatools.vba._io import read_vba_lines
    return read_vba_lines(filepath)


def _code_lines_for_lint(filepath: str, lines: list[str]) -> list[str]:
    """Blank exported class/form designer metadata without shifting line numbers."""
    extension = os.path.splitext(filepath)[1].lower()
    if extension not in (".cls", ".frm", ".dsr"):
        return lines

    count = designer_preamble_length(lines)
    return ["'"] * count + lines[count:]
