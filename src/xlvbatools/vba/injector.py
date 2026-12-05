"""
VBA Injector
=============
Injects VBA source code from plain-text files on disk back into an Excel
workbook (.xlsm). Creates automatic backups before injection.

Standard and class modules are injected by removing the old component
and importing the file via VBE.
Document modules (sheet code-behinds) are injected by clearing and
replacing the CodeModule content line by line.

Usage:
    from xlvbatools import Project

    result = Project.from_config().inject()

    results = inject_all("workbook.xlsm", "vba_source/")
    success = inject_component("workbook.xlsm", "vba_source/", "modMain")
"""

import gc
import logging
import os
import shutil
from pathlib import Path, PureWindowsPath
import re
import tempfile
from contextlib import nullcontext

from xlvbatools.core.session import ExcelSession
from xlvbatools.vba._io import VBE_ENCODING, read_vba_text
from xlvbatools.vba.constants import (
    VB_COMP_TYPES,
    TYPE_ACTIVEX_DESIGNER,
    TYPE_DOCUMENT as _TYPE_DOCUMENT,
    TYPE_USERFORM,
    designer_preamble_length,
)
from xlvbatools.vba.manifest import Manifest

logger = logging.getLogger(__name__)

# Default backup limit
_DEFAULT_BACKUP_LIMIT = 5
_VB_NAME_RE = re.compile(r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"', re.IGNORECASE | re.MULTILINE)


def inject_all(
    workbook_path: str,
    source_dir: str,
    backup: bool = True,
    dry_run: bool = False,
    backup_limit: int = _DEFAULT_BACKUP_LIMIT,
    *,
    snapshots_dir: str | None = None,
    _session=None,
    _raise_on_error: bool = False,
) -> list[dict]:
    """
    Inject all VBA components from source files into the workbook.

    Parameters
    ----------
    workbook_path : str
        Path to the .xlsm workbook.
    source_dir : str
        Path to the vba_source/ directory.
    backup : bool
        Create a backup before injection (default True).
    dry_run : bool
        If True, report what would be injected without making changes.
    backup_limit : int
        Max number of backup files to keep.

    Returns
    -------
    list of dict
        Injection results for each component.
    """
    wb_path = os.path.abspath(workbook_path)
    src_dir = os.path.abspath(source_dir)

    if not os.path.isdir(src_dir):
        raise FileNotFoundError(f"VBA source directory not found: {src_dir}")

    # Load manifest to know what to inject
    manifest_path = os.path.join(src_dir, "manifest.json")
    if os.path.exists(manifest_path):
        manifest = Manifest.load(manifest_path)
    else:
        # Fall back to scanning the directory structure when no manifest exists
        manifest = _scan_source_dir(src_dir)

    for item in manifest.components:
        path = Path(src_dir) / item.file
        if not path.is_file():
            raise FileNotFoundError(f"Source file for {item.name} not found: {path}")

    if dry_run:
        return [
            {"name": c.name, "file": c.file, "action": "would inject", "status": "dry-run"}
            for c in manifest.components
        ]

    if backup:
        _create_backup(wb_path, src_dir, backup_limit, snapshots_dir)

    results = []

    session_context = (
        nullcontext(_session) if _session is not None
        else ExcelSession(wb_path, visible=False, save_on_exit=True)
    )
    with session_context as session:
        vb_project = None
        try:
            vb_project = session.vb_project

            for comp_info in manifest.components:
                filepath = os.path.join(src_dir, comp_info.file)
                try:
                    _inject_single(vb_project, comp_info.name, filepath, comp_info.type_code)
                    results.append({
                        "name": comp_info.name,
                        "file": comp_info.file,
                        "status": "injected",
                    })
                    logger.info(f"Injected: {comp_info.name}")
                except Exception as e:
                    results.append({
                        "name": comp_info.name,
                        "file": comp_info.file,
                        "status": "error",
                        "error": str(e),
                    })
                    logger.error(f"Failed to inject {comp_info.name}: {e}")

            failed = [item for item in results if item.get("status") == "error"]
            if failed:
                if _session is None:
                    session.save_on_exit = False
                if _raise_on_error:
                    details = "; ".join(
                        f"{item.get('name')}: {item.get('error', 'injection failed')}"
                        for item in failed
                    )
                    raise RuntimeError(f"VBA injection failed: {details}")
        finally:
            vb_project = None
            gc.collect()

    return results


def inject_component(
    workbook_path: str,
    source_dir: str,
    component_name: str,
    backup: bool = True,
    *,
    backup_limit: int = _DEFAULT_BACKUP_LIMIT,
    snapshots_dir: str | None = None,
    _session=None,
    _raise_on_error: bool = False,
) -> bool:
    """
    Inject a single VBA component by name.

    Returns True on success, False on failure.
    """
    wb_path = os.path.abspath(workbook_path)
    src_dir = os.path.abspath(source_dir)

    # Find the component file
    filepath, type_code = _find_component_file(src_dir, component_name)
    if filepath is None:
        if _raise_on_error:
            raise FileNotFoundError(f"Component file not found for: {component_name}")
        logger.error(f"Component file not found for: {component_name}")
        return False

    if backup:
        _create_backup(wb_path, src_dir, backup_limit, snapshots_dir)

    try:
        session_context = (
            nullcontext(_session) if _session is not None
            else ExcelSession(wb_path, visible=False, save_on_exit=True)
        )
        with session_context as session:
            vb_project = None
            try:
                vb_project = session.vb_project
                _inject_single(vb_project, component_name, filepath, type_code)
                logger.info(f"Injected: {component_name}")
                return True
            finally:
                vb_project = None
                gc.collect()
    except Exception as e:
        logger.error(f"Failed to inject {component_name}: {e}")
        if _raise_on_error:
            raise
        return False


def _inject_single(vb_project, name: str, filepath: str, type_code: int):
    """Inject a single component into the VBE project."""
    if type_code == _TYPE_DOCUMENT:
        _inject_document_module(vb_project, name, filepath)
    else:
        _inject_importable_module(vb_project, name, filepath, type_code)


def _inject_importable_module(vb_project, name: str, filepath: str, type_code: int):
    """
    Inject a standard or class module by removing the old one and importing the file.

    VBE Import reads source in the Windows ANSI code page.
    """
    content = read_vba_text(filepath)
    vb_name_match = _VB_NAME_RE.search(content)
    if vb_name_match is not None and vb_name_match.group(1).casefold() != name.casefold():
        raise ValueError(
            f"Attribute VB_Name {vb_name_match.group(1)!r} does not match expected component {name!r}"
        )
    with tempfile.TemporaryDirectory() as temp_dir:
        # Use the original filename: UserForm/Designer resources are referenced by basename.
        temp_path = Path(temp_dir) / Path(filepath).name
        temp_path.write_text(content, encoding=VBE_ENCODING, newline="\r\n")
        if type_code in (TYPE_USERFORM, TYPE_ACTIVEX_DESIGNER):
            lines = content.splitlines()
            preamble = "\n".join(lines[:designer_preamble_length(lines)])
            resource_ext = "frx" if type_code == TYPE_USERFORM else "dsx"
            resource_label = "UserForm" if type_code == TYPE_USERFORM else "ActiveX Designer"
            for filename in re.findall(
                rf'^\s*\w+\s*=\s*"([^"]+\.{resource_ext})"\s*:', preamble, re.I | re.M
            ):
                if Path(filename).name != filename:
                    raise ValueError(f"Expected a sibling {resource_label} resource: {filename}")
                resource = Path(filepath).with_name(filename)
                if not resource.is_file():
                    raise FileNotFoundError(f"Missing {resource_label} resource: {resource}")
                shutil.copy2(resource, temp_path.with_name(filename))

        existing = None
        imported = None
        try:
            for existing in vb_project.VBComponents:
                if existing.Name.casefold() == name.casefold():
                    vb_project.VBComponents.Remove(existing)
                    break
            existing = None
            imported = vb_project.VBComponents.Import(str(temp_path))
            if imported.Name.casefold() != name.casefold():
                created_name = imported.Name
                try:
                    vb_project.VBComponents.Remove(imported)
                except Exception:
                    pass
                raise ValueError(f"Expected to import {name}, but Excel created {created_name}")
        finally:
            existing = None
            imported = None


def _inject_document_module(vb_project, name: str, filepath: str):
    """
    Inject a document module (sheet code-behind) by clearing and replacing
    the CodeModule content. Document modules can't be removed/re-imported.
    """
    # Find the existing document module
    comp = None
    for c in vb_project.VBComponents:
        if c.Name.casefold() == name.casefold():
            comp = c
            break

    if comp is None:
        raise ValueError(f"Document module not found in workbook: {name}")

    # Read the new source
    new_code = read_vba_text(filepath)

    # Normalize line endings to Windows CRLF (\r\n) for VBE Compatibility
    normalized_code = new_code.replace("\r\n", "\n").replace("\n", "\r\n")

    # Clear existing code
    cm = None
    try:
        cm = comp.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)

        # Insert new code in a single bulk operation
        if normalized_code:
            cm.AddFromString(normalized_code)

        logger.debug(f"Replaced document module: {name} ({len(normalized_code.splitlines())} lines)")
    finally:
        cm = None
        comp = None


def _find_component_file(source_dir: str, name: str) -> tuple:
    """Find a component file by name in the source directory."""
    if not name or name in {".", ".."} or PureWindowsPath(name).name != name:
        raise ValueError(f"Expected a component name: {name!r}")
    # Check manifest first
    manifest_path = os.path.join(source_dir, "manifest.json")
    manifest = Manifest.load(manifest_path)
    comp = manifest.find(name)
    if comp:
        filepath = os.path.join(source_dir, comp.file)
        if os.path.exists(filepath):
            return filepath, comp.type_code

    # Fall back to scanning directories
    for type_code, info in VB_COMP_TYPES.items():
        dirname, ext = info["dir"], info["ext"]
        directory = Path(source_dir) / dirname
        if directory.is_dir():
            expected = (name + ext).casefold()
            for candidate in directory.iterdir():
                if candidate.name.casefold() == expected and candidate.is_file():
                    return str(candidate), type_code

    return None, None


def _scan_source_dir(source_dir: str) -> Manifest:
    """Build a manifest by scanning the source directory structure."""
    from xlvbatools.vba.manifest import ComponentInfo, compute_file_hash

    components = []
    for type_code, info in VB_COMP_TYPES.items():
        dirname, ext, type_name = info["dir"], info["ext"], info["name"]
        dir_path = os.path.join(source_dir, dirname)
        if not os.path.isdir(dir_path):
            continue
        for fname in sorted(os.listdir(dir_path)):
            if not fname.casefold().endswith(ext):
                continue
            name = os.path.splitext(fname)[0]
            filepath = os.path.join(dir_path, fname)
            line_count = len(read_vba_text(filepath).splitlines())
            components.append(ComponentInfo(
                name=name,
                type_code=type_code,
                type_name=type_name,
                file=os.path.join(dirname, fname),
                line_count=line_count,
                sha256=compute_file_hash(filepath),
            ))

    return Manifest(components=components)


def _create_backup(workbook_path: str, source_dir: str, limit: int = _DEFAULT_BACKUP_LIMIT,
                   snapshots_dir: str | None = None):
    """Create a backup of the workbook and VBA source as a rolling snapshot."""
    from xlvbatools.snapshot.manager import _SnapshotStore
    from xlvbatools.config.loader import load_config
    if snapshots_dir is None:
        snapshots_dir = load_config(os.path.dirname(workbook_path)).snapshots_path
    mgr = _SnapshotStore(
        workbook_path=workbook_path,
        vba_source_dir=source_dir,
        snapshots_dir=snapshots_dir,
        rolling_limit=limit,
    )
    mgr.create(description="pre-injection_backup", _injection_backup=True)
