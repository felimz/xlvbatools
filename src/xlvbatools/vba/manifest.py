"""
VBA Manifest Manager
=====================
Reads and writes the manifest.json file that tracks VBA component metadata
(name, type, file path, line count, hash) for a vba_source/ directory.
"""

import hashlib
import json
import logging
import os
from pathlib import Path, PureWindowsPath
from dataclasses import dataclass, field, asdict
from typing import List, Optional

from xlvbatools.vba.constants import VB_COMP_TYPES

logger = logging.getLogger(__name__)


def get_type_info(vb_type: int) -> dict:
    """Get directory and extension info for a VBE component type."""
    return VB_COMP_TYPES.get(vb_type, {"name": "unknown", "dir": "other", "ext": ".txt"})


@dataclass
class ComponentInfo:
    """Metadata for a single VBA component."""
    name: str
    type_code: int
    type_name: str
    file: str
    line_count: int = 0
    sha256: str = ""

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class Manifest:
    """VBA source manifest tracking all components."""
    workbook: str = ""
    extracted_at: str = ""
    components: List[ComponentInfo] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "workbook": self.workbook,
            "extracted_at": self.extracted_at,
            "components": [c.to_dict() for c in self.components],
        }

    def save(self, manifest_path: str):
        """Write the manifest to a JSON file."""
        parent = os.path.dirname(manifest_path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(manifest_path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, indent=2)
        logger.info(f"Manifest written: {manifest_path} ({len(self.components)} components)")

    @classmethod
    def load(cls, manifest_path: str) -> "Manifest":
        """Load a manifest from a JSON file."""
        if not os.path.exists(manifest_path):
            return cls()
        with open(manifest_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            raise ValueError(f"Manifest must be a JSON object: {manifest_path}")
        raw_components = data.get("components", [])
        if not isinstance(raw_components, list):
            raise ValueError(f"Manifest 'components' must be a list: {manifest_path}")
        components: List[ComponentInfo] = []
        for entry in raw_components:
            if not isinstance(entry, dict):
                raise ValueError(f"Manifest component entry must be an object: {entry!r}")
            try:
                comp = ComponentInfo(**entry)
            except TypeError as error:
                raise ValueError(f"Invalid manifest component entry: {error}") from error
            if not isinstance(comp.name, str) or not comp.name:
                raise ValueError(f"Manifest component name must be a non-empty string: {entry!r}")
            if not isinstance(comp.file, str) or not comp.file.strip():
                raise ValueError(f"Manifest component file must be a non-empty string: {entry!r}")
            if type(comp.type_code) is not int:
                raise ValueError(f"Manifest component type_code must be an int: {entry!r}")
            if not isinstance(comp.type_name, str):
                raise ValueError(f"Manifest component type_name must be a string: {entry!r}")
            components.append(comp)
        root = Path(manifest_path).resolve().parent
        for item in components:
            # Paths in manifests written on Windows also work on POSIX.
            relative = PureWindowsPath(item.file)
            path = root.joinpath(*relative.parts)
            resolved = path.resolve()
            if (
                relative.anchor
                or ".." in relative.parts
                or resolved == root
                or not resolved.is_relative_to(root)
            ):
                raise ValueError(f"Component file outside VBA source: {item.file}")
            item.file = relative.as_posix()
        workbook = data.get("workbook", "")
        extracted_at = data.get("extracted_at", "")
        if not isinstance(workbook, str) or not isinstance(extracted_at, str):
            raise ValueError(f"Manifest metadata fields must be strings: {manifest_path}")
        return cls(
            workbook=workbook,
            extracted_at=extracted_at,
            components=components,
        )

    def find(self, name: str) -> Optional[ComponentInfo]:
        """Find a component by name (case-insensitive)."""
        for c in self.components:
            if c.name.lower() == name.lower():
                return c
        return None


def compute_file_hash(filepath: str) -> str:
    """Compute SHA-256 hash of a file (first 16 hex chars)."""
    hasher = hashlib.sha256()
    with open(filepath, "rb") as f:
        while chunk := f.read(8192):
            hasher.update(chunk)
    return hasher.hexdigest()[:16]
