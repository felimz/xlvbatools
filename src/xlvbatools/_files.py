"""Publish staged files while retaining overwritten entries for rollback."""

from contextlib import ExitStack
import os
from pathlib import Path
from typing import Collection


def publish_tree(
    staged: Path,
    destination: Path,
    previous: Path,
    rollback: ExitStack,
    *,
    replace_directories: Collection[str] = (),
) -> None:
    """Merge staged files. Named component folders are replaced in full."""
    if not destination.exists():
        destination.mkdir(parents=True)
        rollback.callback(destination.rmdir)
    names = set(replace_directories) | {child.name for child in staged.iterdir()}
    for name in sorted(names, key=lambda n: (n == "manifest.json", n)):
        incoming = staged / name
        target = destination / name
        if target.resolve() != target or target.is_symlink():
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
