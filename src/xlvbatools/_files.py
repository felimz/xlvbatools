"""Publish staged files while retaining overwritten entries for rollback."""

from contextlib import ExitStack
import os
from pathlib import Path
from typing import Collection


def _is_link(path: Path) -> bool:
    is_junction = getattr(os.path, "isjunction", None)
    return path.is_symlink() or (is_junction is not None and is_junction(path))


def publish_tree(
    staged: Path,
    destination: Path,
    previous: Path,
    rollback: ExitStack,
    *,
    replace_directories: Collection[str] = (),
) -> None:
    """Merge staged files. Named component folders are replaced in full."""
    if _is_link(destination):
        raise ValueError(f"Cannot publish into a linked destination: {destination}")
    if not destination.exists():
        destination.mkdir(parents=True)
        rollback.callback(destination.rmdir)
    dest_resolved = destination.resolve()
    names = set(replace_directories) | {child.name for child in staged.iterdir()}
    for name in sorted(names, key=lambda n: (n == "manifest.json", n)):
        incoming = staged / name
        target = dest_resolved / name
        if _is_link(target) or target.resolve().parent != dest_resolved:
            raise ValueError(f"Cannot replace a linked destination: {target}")
        if incoming.is_dir() and target.is_dir() and name not in replace_directories:
            publish_tree(incoming, target, previous / name, rollback)
            continue
        if target.exists():
            if target.is_dir() != (incoming.is_dir() or name in replace_directories):
                raise ValueError(f"Conflicting file and directory at {target}")
            previous.mkdir(parents=True, exist_ok=True)
            old = previous / name
            os.replace(target, old)
            rollback.callback(os.replace, old, target)
        if incoming.exists():
            os.replace(incoming, target)
            rollback.callback(os.replace, target, incoming)
