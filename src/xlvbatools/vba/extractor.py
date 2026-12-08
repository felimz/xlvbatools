"""
VBA Extractor
==============
Extracts VBA components from an Excel workbook (.xlsm) to plain-text files
on disk, organized by component type (modules/, classes/, sheets/).

Standard and class modules are exported via VBE Export method.
Document modules (sheet code-behinds, ThisWorkbook) are read line-by-line
from the CodeModule since VBE Export is not supported for them.

Usage:
    from xlvbatools import Project

    result = Project.from_config().extract()

    manifest = extract_all("workbook.xlsm", "vba_source/")
    result = extract_component("workbook.xlsm", "modMain", "vba_source/")
    components = list_components("workbook.xlsm")
"""

import datetime
import gc
import logging
import os
import shutil
import tempfile
from pathlib import Path
from contextlib import ExitStack, contextmanager, nullcontext

from xlvbatools._files import publish_tree
from xlvbatools.vba._io import VBE_ENCODING

from xlvbatools.core.session import ExcelSession
from xlvbatools.vba.constants import (
    TYPE_DOCUMENT as _TYPE_DOCUMENT,
)
from xlvbatools.vba.manifest import (
    ComponentInfo, Manifest, get_type_info, compute_file_hash,
)

logger = logging.getLogger(__name__)


def list_components(workbook_path: str, *, _session=None) -> list[dict]:
    """
    List all VBA components in a workbook without extracting.

    Returns a list of dicts with keys: name, type_code, type_name, line_count.
    """
    wb_path = os.path.abspath(workbook_path)
    components = []

    session_context = (
        nullcontext(_session) if _session is not None
        else ExcelSession(wb_path, visible=False, save_on_exit=False, read_only=True)
    )
    with session_context as session:
        vb_project = None
        comp = None
        try:
            vb_project = session.vb_project
            for comp in vb_project.VBComponents:
                type_code = comp.Type
                type_info = get_type_info(type_code)
                line_count = comp.CodeModule.CountOfLines if comp.CodeModule else 0
                components.append({
                    "name": comp.Name,
                    "type_code": type_code,
                    "type_name": type_info["name"],
                    "line_count": line_count,
                })
        finally:
            comp = None
            vb_project = None
            gc.collect()

    return sorted(components, key=lambda c: (c["type_code"], c["name"]))


def extract_component(
    workbook_path: str,
    component_name: str,
    output_dir: str,
    *,
    _session=None,
) -> dict | None:
    """
    Extract a single VBA component by name.

    Returns a dict with component info, or None if not found.
    """
    wb_path = os.path.abspath(workbook_path)
    out_dir = os.path.abspath(output_dir)

    session_context = (
        nullcontext(_session) if _session is not None
        else ExcelSession(wb_path, visible=False, save_on_exit=False, read_only=True)
    )
    with session_context as session:
        vb_project = None
        comp = None
        c = None
        try:
            vb_project = session.vb_project
            for c in vb_project.VBComponents:
                if c.Name.lower() == component_name.lower():
                    comp = c
                    break

            if comp is None:
                return None

            with _staged_export(out_dir) as staged:
                info = _extract_single(comp, str(staged))
            return info.to_dict()
        finally:
            c = None
            comp = None
            vb_project = None
            gc.collect()


def extract_all(
    workbook_path: str,
    output_dir: str,
    *,
    _session=None,
) -> dict:
    """
    Extract all VBA components from a workbook to disk.

    Creates the directory structure:
        output_dir/
            modules/     (.bas files)
            classes/     (.cls files)
            sheets/      (.bas files for document modules)
            manifest.json

    Returns the manifest as a dict.
    """
    wb_path = os.path.abspath(workbook_path)
    out_dir = os.path.abspath(output_dir)

    component_dirs = ("modules", "classes", "sheets", "forms", "designers", "other")
    with _staged_export(out_dir, replace_directories=component_dirs) as staged:
        # Create output directories
        for subdir in ("modules", "classes", "sheets"):
            os.makedirs(os.path.join(staged, subdir), exist_ok=True)

        components = []

        session_context = (
            nullcontext(_session) if _session is not None
            else ExcelSession(wb_path, visible=False, save_on_exit=False, read_only=True)
        )
        with session_context as session:
            vb_project = None
            comp = None
            try:
                vb_project = session.vb_project
                for comp in vb_project.VBComponents:
                    components.append(_extract_single(comp, str(staged)))
            finally:
                comp = None
                vb_project = None
                # Release VBE enumerators and component proxies while Excel is still
                # alive; deferring their finalizers until after targeted process exit
                # produces noisy RPC_SERVER_UNAVAILABLE fatal-exception reports.
                gc.collect()

        # Build and save manifest
        manifest = Manifest(
            workbook=os.path.basename(wb_path),
            extracted_at=datetime.datetime.now().isoformat(timespec="seconds"),
            components=sorted(components, key=lambda c: (c.type_code, c.name)),
        )
        manifest_path = os.path.join(staged, "manifest.json")
        manifest.save(manifest_path)

    logger.info(f"Extracted {len(components)} components from {os.path.basename(wb_path)}")
    return manifest.to_dict()


@contextmanager
def _staged_export(output_dir: str, *, replace_directories: tuple[str, ...] = ()):
    target = Path(output_dir).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as temporary:
        staged = Path(temporary) / "source"
        staged.mkdir()
        yield staged
        with ExitStack() as rollback:
            publish_tree(
                staged,
                target,
                Path(temporary) / "previous",
                rollback,
                replace_directories=replace_directories,
            )
            rollback.pop_all()


def _extract_single(comp, output_dir: str) -> ComponentInfo:
    """Extract a single VBE component to the appropriate subdirectory."""
    type_code = comp.Type
    type_info = get_type_info(type_code)
    name = comp.Name

    subdir = os.path.join(output_dir, type_info["dir"])
    os.makedirs(subdir, exist_ok=True)
    filepath = os.path.join(subdir, f"{name}{type_info['ext']}")

    try:
        if type_code == _TYPE_DOCUMENT:
            _export_code_module(comp, filepath)
        else:
            _export_via_vbe(comp, filepath)

        # Compute metadata
        line_count = _count_lines(filepath)
        sha = compute_file_hash(filepath)

        info = ComponentInfo(
            name=name,
            type_code=type_code,
            type_name=type_info["name"],
            file=Path(filepath).relative_to(output_dir).as_posix(),
            line_count=line_count,
            sha256=sha,
        )
        logger.debug(f"Extracted: {name} -> {info.file} ({line_count} lines)")
        return info

    except Exception as e:
        raise RuntimeError(f"Failed to extract {name}: {e}") from e


def _export_via_vbe(comp, filepath: str):
    """Export a component using the VBE Export method."""
    # VBE Export writes in the system ANSI code page, so we use a temp file
    # and then normalize to UTF-8
    with tempfile.TemporaryDirectory() as temp_dir:
        exported = Path(temp_dir) / Path(filepath).name
        comp.Export(str(exported))
        content = exported.read_text(encoding=VBE_ENCODING)
        Path(filepath).write_text(content, encoding="utf-8", newline="\r\n")
        # Designer files can reference binary resources by their exported basename.
        for companion in exported.parent.iterdir():
            if companion != exported:
                shutil.copy2(companion, Path(filepath).parent / companion.name)


def _export_code_module(comp, filepath: str):
    """Export a document module by reading CodeModule lines."""
    cm = comp.CodeModule
    total_lines = cm.CountOfLines
    if total_lines == 0:
        with open(filepath, "w", encoding="utf-8", newline="\r\n") as f:
            f.write("")
        return

    # Read all lines at once and normalize line endings to prevent '\r\r\n' translation issues
    code = cm.Lines(1, total_lines).replace("\r\n", "\n").replace("\r", "\n")
    with open(filepath, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(code)
        if not code.endswith("\n"):
            f.write("\n")


def _count_lines(filepath: str) -> int:
    """Count non-empty lines in a file."""
    with open(filepath, "r", encoding="utf-8") as f:
        return sum(1 for line in f if line.strip())
