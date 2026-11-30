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
        components = [
            ComponentInfo(**c) for c in data.get("components", [])
        ]
        root = Path(manifest_path).resolve().parent
        for item in components:
            # Paths in manifests written on Windows also work on POSIX.
            relative = PureWindowsPath(item.file)
            path = root.joinpath(*relative.parts)
            if relative.anchor or ".." in relative.parts or not path.resolve().is_relative_to(root):
                raise ValueError(f"Component file outside VBA source: {item.file}")
            item.file = relative.as_posix()
        return cls(
            workbook=data.get("workbook", ""),
            extracted_at=data.get("extracted_at", ""),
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
