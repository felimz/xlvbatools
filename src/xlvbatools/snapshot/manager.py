"""
Snapshot Manager
=================
Timestamped checkpoint/rollback system for workbook and VBA source state.

Every snapshot is identified by an ISO-8601 compact timestamp. Rapid snapshots
created in the same second receive a deterministic numeric suffix.
Each checkpoint stores a workbook copy, an optional VBA archive, and Git provenance.

Usage:
    from xlvbatools import Project

    snapshots = Project.from_config().snapshots()
    record = snapshots.create(description="before refactor")
    snapshots.list()
    snapshots.restore(record)
    snapshots.prune(keep=10)
"""

from contextlib import ExitStack, contextmanager
import datetime
import functools
import hashlib
import json
import logging
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from typing import Optional

from xlvbatools._files import publish_tree
from xlvbatools.vba._io import read_vba_lines

logger = logging.getLogger(__name__)

TS_FORMAT = "%Y%m%dT%H%M%S"
SnapshotLog = list[dict]
_ALLOWED_WORKBOOK_EXTENSIONS = frozenset({".xls", ".xlsb", ".xlsm", ".xlam", ".xltm"})
_MAX_ARCHIVE_FILES = 10_000
_MAX_ARCHIVE_BYTES = 256 * 1024 * 1024


def _safe_unpack_zip(archive: Path, destination: Path) -> None:
    """Extract a zip archive while rejecting path traversal, symlinks, and zip bombs."""
    dest_resolved = destination.resolve()
    total_bytes = 0
    with zipfile.ZipFile(archive, "r") as zf:
        infos = zf.infolist()
        if len(infos) > _MAX_ARCHIVE_FILES:
            raise ValueError(f"Snapshot archive exceeds max file count ({_MAX_ARCHIVE_FILES}): {archive}")
        for info in infos:
            mode = (info.external_attr >> 16) & 0o170000
            if mode == stat.S_IFLNK:
                raise ValueError(f"Snapshot archive contains symlink member: {info.filename}")
            member_path = Path(info.filename)
            if member_path.is_absolute() or ".." in member_path.parts:
                raise ValueError(f"Snapshot archive contains unsafe member path: {info.filename}")
            target = (dest_resolved / member_path).resolve()
            if target != dest_resolved and not target.is_relative_to(dest_resolved):
                raise ValueError(f"Snapshot archive member escapes destination: {info.filename}")
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            total_bytes += info.file_size
            if total_bytes > _MAX_ARCHIVE_BYTES:
                raise ValueError(f"Snapshot archive exceeds uncompressed size cap: {archive}")
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info, "r") as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst, length=65536)


def _copy_tree_rejecting_symlinks(src: Path, dst: Path) -> None:
    """Copy a directory tree without following symlinks or junctions."""
    is_junction = getattr(os.path, "isjunction", None)
    dst.mkdir(parents=True, exist_ok=True)
    for root, dirs, files in os.walk(src, followlinks=False):
        root_path = Path(root)
        rel = root_path.relative_to(src)
        target_root = dst / rel
        target_root.mkdir(parents=True, exist_ok=True)
        safe_dirs = []
        for d in sorted(dirs):
            candidate = root_path / d
            if candidate.is_symlink() or (is_junction is not None and is_junction(candidate)):
                logger.warning("Skipping linked directory in VBA source: %s", candidate)
                continue
            safe_dirs.append(d)
        dirs[:] = safe_dirs
        for f in sorted(files):
            candidate = root_path / f
            if candidate.is_symlink():
                logger.warning("Skipping symlink in VBA source: %s", candidate)
                continue
            shutil.copy2(candidate, target_root / f)


def _snapshot_order(entry):
    stamp, _, sequence = entry["snapshot_id"].partition("-")
    return stamp, int(sequence or 0)


def _serialized(method):
    """Serialize a complete snapshot mutation, including metadata updates."""
    @functools.wraps(method)
    def wrapper(self, *args, **kwargs):
        with self._lock():
            return method(self, *args, **kwargs)
    return wrapper


class _SnapshotStore:
    """
    Manages timestamped snapshots for workbook and VBA source state.

    Parameters
    ----------
    workbook_path : str
        Path to the .xlsm workbook.
    vba_source_dir : str
        Path to the vba_source/ directory.
    snapshots_dir : str
        Directory where snapshots are stored.
    rolling_limit : int
        Max number of rolling (non-milestone) snapshots before auto-pruning.
    """

    def __init__(
        self,
        workbook_path: str,
        vba_source_dir: str,
        snapshots_dir: str,
        rolling_limit: int = 10,
    ):
        self.workbook_path = str(Path(workbook_path).resolve())
        self.vba_source_dir = str(Path(vba_source_dir).resolve())
        self.snapshots_dir = str(Path(snapshots_dir).resolve())
        if rolling_limit < 1:
            raise ValueError("rolling_limit must be at least one")
        self.rolling_limit = rolling_limit
        self._log_path = os.path.join(self.snapshots_dir, "snapshot_log.json")
        self._lock_state = threading.local()

    def _slugify(self, text: str) -> str:
        """Convert a description into a filesystem-safe slug."""
        if not text:
            return ""
        import re
        slug = text.lower().strip()
        slug = re.sub(r'[^a-z0-9\-_ ]', '', slug)
        slug = re.sub(r'[\s\-]+', '-', slug)
        return slug[:40].strip('-')

    def _get_git_info(self) -> Optional[dict]:
        """Query branch name, commit hash, and dirty status in one bounded git call."""
        try:
            cwd = os.path.dirname(self.workbook_path)
            res = subprocess.run(
                ["git", "status", "--porcelain=v2", "--branch"],
                capture_output=True,
                text=True,
                check=False,
                cwd=cwd,
                timeout=2.0,
            )
            if res.returncode != 0:
                return None

            branch = "unknown"
            commit = "unknown"
            is_dirty = False
            for line in res.stdout.splitlines():
                if line.startswith("# branch.oid "):
                    oid = line[len("# branch.oid "):].strip()
                    if oid and oid != "(initial)":
                        commit = oid
                elif line.startswith("# branch.head "):
                    head = line[len("# branch.head "):].strip()
                    branch = "HEAD" if head == "(detached)" else (head or "unknown")
                elif not line.startswith("#") and line.strip():
                    is_dirty = True

            return {
                "branch": branch,
                "commit": commit,
                "dirty": is_dirty,
            }
        except Exception:
            return None

    def create(
        self,
        description: str = "",
        milestone: bool = False,
        *,
        _defer_prune: bool = False,
        _injection_backup: bool = False,
        _workbook_source: Path | None = None,
    ) -> str:
        """
        Create a new snapshot.

        Returns the snapshot ID (timestamp string).
        """
        # Gather git metadata before acquiring the exclusive snapshot lock.
        git_info = self._get_git_info()
        return self._create_locked(
            description=description,
            milestone=milestone,
            git_info=git_info,
            _defer_prune=_defer_prune,
            _injection_backup=_injection_backup,
            _workbook_source=_workbook_source,
        )

    @_serialized
    def _create_locked(
        self,
        description: str = "",
        milestone: bool = False,
        *,
        git_info: Optional[dict] = None,
        _defer_prune: bool = False,
        _injection_backup: bool = False,
        _workbook_source: Path | None = None,
    ) -> str:
        now = datetime.datetime.now(datetime.timezone.utc)
        base_snapshot_id = now.strftime(TS_FORMAT)
        log = self._load_log()
        if log:
            latest_stamp = max(entry["snapshot_id"].partition("-")[0] for entry in log)
            if latest_stamp > base_snapshot_id:
                base_snapshot_id = latest_stamp
        sequences = [
            int(identifier.partition("-")[2] or 0)
            for entry in log
            if (identifier := entry["snapshot_id"]).partition("-")[0] == base_snapshot_id
        ]
        snapshot_id = (
            f"{base_snapshot_id}-{max(sequences) + 1:03d}" if sequences else base_snapshot_id
        )
        self._check_source_location()

        subfolder = "milestones" if milestone else "rolling"
        dest_dir = self._artifact_path(subfolder)
        os.makedirs(dest_dir, exist_ok=True)

        slug = self._slugify(description)
        suffix = f"_{slug}" if slug else ""

        folder = Path(dest_dir)
        workbook = Path(self.workbook_path)
        basename = snapshot_id + suffix
        extension = (
            workbook.suffix
            if workbook.suffix.casefold() in _ALLOWED_WORKBOOK_EXTENSIONS
            else ".xlsm"
        )
        binary = folder / (basename + extension)
        source_name = f"{subfolder}/{basename}_vba"
        archive = folder / (basename + "_vba.zip")
        source = Path(self.vba_source_dir)
        binary_source = workbook if _workbook_source is None else _workbook_source
        if not binary_source.is_file():
            raise FileNotFoundError(f"Workbook not found: {workbook}")

        with tempfile.TemporaryDirectory(dir=folder) as staging, ExitStack() as rollback:
            staged_binary = Path(staging) / binary.name
            shutil.copy2(binary_source, staged_binary)
            has_source = source.is_dir()
            if has_source:
                staged_source = Path(staging) / "source"
                _copy_tree_rejecting_symlinks(source, staged_source)
                vba_hash = self._hash_vba_source(str(staged_source))
                staged_zip = shutil.make_archive(str(staged_source), "zip", staged_source)
                os.replace(staged_zip, archive)
                rollback.callback(archive.unlink, missing_ok=True)
            else:
                vba_hash = self._hash_vba_source(self.vba_source_dir)
            entry = {
                "snapshot_id": snapshot_id,
                "timestamp": now.isoformat(timespec="seconds"),
                "description": description,
                "workbook_file": f"{subfolder}/{binary.name}",
                "workbook_hash": self._hash_file(str(staged_binary)),
                "workbook_size_bytes": staged_binary.stat().st_size,
                "vba_source_dir": source_name if has_source else None,
                "vba_hash": vba_hash,
                "vba_archive_hash": self._hash_file(str(archive)) if has_source else None,
                "milestone": milestone,
                "git": git_info,
            }
            os.replace(staged_binary, binary)
            rollback.callback(binary.unlink, missing_ok=True)
            rolling = [item for item in log if not item.get("milestone")]
            if _injection_backup:
                entry["injection_backup"] = True
                rolling = [
                    item for item in rolling if item.get(
                        "injection_backup", item.get("description") == "pre-injection_backup",
                    )
                ]
            prune_count = max(0, len(rolling) + 1 - self.rolling_limit)
            expired = [] if milestone or _defer_prune else rolling[:prune_count]
            self._save_log([item for item in log if item not in expired] + [entry])
            rollback.pop_all()
        for item in expired:
            try:
                self._delete_snapshot_files(item)
            except OSError as exc:
                logger.warning("Failed to delete expired snapshot %s: %s", item.get("snapshot_id"), exc)
        logger.info(f"Snapshot created: {snapshot_id} ({description or 'no description'})")
        return snapshot_id

    def list(self) -> SnapshotLog:
        """List all snapshots sorted chronologically."""
        return self._load_log()

    def info(self, identifier: str) -> dict | None:
        """Get details for a specific snapshot."""
        return self._find(identifier)

    @_serialized
    def restore(self, identifier: str, safety_snapshot: bool = True) -> bool:
        """
        Restore workbook and VBA source from a snapshot.

        Parameters
        ----------
        identifier : str
            Snapshot ID, "latest", prefix, description substring, or index.
        safety_snapshot : bool
            Whether to create a safety snapshot of current state first.
        """
        entry = self._find(identifier)
        if entry is None:
            logger.error(f"Snapshot not found: {identifier}")
            return False

        self._check_source_location()
        workbook = Path(self.workbook_path)
        source = Path(self.vba_source_dir)
        binary = self._artifact_path(entry["workbook_file"])
        if not binary.is_file():
            raise FileNotFoundError(f"Snapshot workbook not found: {binary}")
        # Verify both layers before touching the live project or its retention history.
        workbook.parent.mkdir(parents=True, exist_ok=True)
        with ExitStack() as staging:
            wb_stage = Path(staging.enter_context(tempfile.TemporaryDirectory(dir=workbook.parent)))
            new_binary = wb_stage / "workbook"
            shutil.copy2(binary, new_binary)
            if entry.get("workbook_hash") and self._hash_file(str(new_binary)) != entry["workbook_hash"]:
                raise ValueError(f"Snapshot workbook checksum mismatch: {binary}")

            restored_source = None
            if entry.get("vba_source_dir"):
                directory = self._artifact_path(entry["vba_source_dir"])
                archive = self._artifact_path(entry["vba_source_dir"] + ".zip")
                source.parent.mkdir(parents=True, exist_ok=True)
                src_stage = Path(staging.enter_context(tempfile.TemporaryDirectory(dir=source.parent)))
                restored_source = src_stage / "new"
                if archive.is_file():
                    expected = entry.get("vba_archive_hash")
                    if expected and self._hash_file(str(archive)) != expected:
                        raise ValueError(f"Snapshot VBA archive checksum mismatch: {archive}")
                    restored_source.mkdir()
                    _safe_unpack_zip(archive, restored_source)
                elif directory.is_dir():
                    _copy_tree_rejecting_symlinks(directory, restored_source)
                else:
                    raise FileNotFoundError(f"Snapshot VBA source not found: {archive}")

            create_safety = safety_snapshot and (
                workbook.exists() or (restored_source is not None and source.exists())
            )
            if create_safety:
                description = f"auto-safety before restoring to {entry['snapshot_id']}"
                recovery_binary = None
                if not workbook.exists():
                    # Pair the surviving edits with the verified recovery workbook.
                    description += " (local source with recovered workbook)"
                    recovery_binary = new_binary
                self.create(
                    description=description,
                    _defer_prune=True,
                    _workbook_source=recovery_binary,
                )

            with ExitStack() as rollback:
                if restored_source is not None:
                    publish_tree(
                        restored_source, source, src_stage / "previous", rollback,
                        replace_directories=("modules", "classes", "sheets", "forms", "designers"),
                    )
                os.replace(new_binary, workbook)
                rollback.pop_all()
            if create_safety:
                self.prune(keep=self.rolling_limit)
        return True

    def diff(self, identifier: str) -> str:
        """Show VBA file differences between a snapshot and current state."""
        entry = self._find(identifier)
        if entry is None:
            return f"Snapshot not found: {identifier}"

        vba_dir = entry.get("vba_source_dir")
        if not vba_dir:
            return "No VBA source in this snapshot"

        vba_snapshot = self._artifact_path(vba_dir)
        vba_zip = self._artifact_path(vba_dir + ".zip")

        if os.path.exists(vba_zip):
            expected = entry.get("vba_archive_hash")
            if expected and self._hash_file(str(vba_zip)) != expected:
                raise ValueError(f"Snapshot VBA archive checksum mismatch: {vba_zip}")
            with tempfile.TemporaryDirectory() as temp_vba:
                _safe_unpack_zip(vba_zip, Path(temp_vba))
                return self._diff_directories(temp_vba, self.vba_source_dir)
        elif os.path.isdir(vba_snapshot):
            return self._diff_directories(str(vba_snapshot), self.vba_source_dir)
        else:
            return "Snapshot VBA directory/archive not found"

    @_serialized
    def prune(self, keep: int = 10) -> int:
        """Remove old rolling snapshots, keeping the most recent `keep`."""
        if keep < 1:
            raise ValueError("keep must be at least one")
        log = self._load_log()
        non_milestones = [e for e in log if not e.get("milestone", False)]

        if len(non_milestones) <= keep:
            return 0

        to_remove = non_milestones[:-keep]
        self._save_log([entry for entry in log if entry not in to_remove])
        for entry in to_remove:
            try:
                self._delete_snapshot_files(entry)
            except OSError as exc:
                logger.warning("Failed to delete pruned snapshot %s: %s", entry.get("snapshot_id"), exc)
        logger.info(f"Pruned {len(to_remove)} old snapshots")
        return len(to_remove)

    # ── Internal Helpers ──

    def _find(self, identifier: str) -> dict | None:
        """Flexible snapshot lookup."""
        log = self._load_log()
        if not log:
            return None

        if identifier.lower() == "latest":
            return log[-1]

        if not identifier.strip():
            return None
        for entry in log:
            if entry["snapshot_id"] == identifier:
                return entry
        try:
            idx = int(identifier)
            if 0 <= idx < len(log):
                return log[idx]
        except ValueError:
            pass

        for matches in (
            [e for e in log if e["snapshot_id"].startswith(identifier)],
            [e for e in log if identifier.casefold() in e["workbook_file"].casefold()],
            [e for e in log if identifier.casefold() in e.get("description", "").casefold()],
        ):
            if len(matches) == 1:
                return matches[0]
            if matches and not identifier.isdecimal():
                return None

        return None

    @contextmanager
    def _lock(self):
        """Acquire the store file lock once per calling thread."""
        lock_path = self._log_path + ".lock"
        if getattr(self._lock_state, "held", False):
            yield
            return

        os.makedirs(self.snapshots_dir, exist_ok=True)
        lock_fd = os.open(lock_path, os.O_CREAT | os.O_RDWR)
        acquired = False
        try:
            for _ in range(50):  # Retry up to 5 seconds
                try:
                    os.lseek(lock_fd, 0, os.SEEK_SET)
                    if sys.platform == "win32":
                        import msvcrt

                        msvcrt.locking(lock_fd, msvcrt.LK_NBLCK, 1)
                    else:
                        import fcntl

                        fcntl.flock(lock_fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
                    acquired = True
                    break
                except OSError:
                    time.sleep(0.1)

            if not acquired:
                raise TimeoutError(
                    f"Could not acquire snapshot lock within 5 seconds: {lock_path}"
                )
        except BaseException:
            os.close(lock_fd)
            raise

        self._lock_state.held = True
        try:
            yield
        finally:
            self._lock_state.held = False
            try:
                os.lseek(lock_fd, 0, os.SEEK_SET)
                if sys.platform == "win32":
                    import msvcrt

                    msvcrt.locking(lock_fd, msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl

                    fcntl.flock(lock_fd, fcntl.LOCK_UN)
            finally:
                os.close(lock_fd)

    def _load_log(self) -> SnapshotLog:
        with self._lock():
            if not os.path.exists(self._log_path):
                return []
            with open(self._log_path, "r", encoding="utf-8") as f:
                entries = json.load(f)
            if not isinstance(entries, list):
                raise ValueError("Snapshot log must contain a list of records")
            for entry in entries:
                if not isinstance(entry, dict) or not isinstance(entry.get("snapshot_id"), str):
                    raise ValueError("Invalid snapshot record or identifier")
                # Authoritative historical formats used either flat artifact names
                # or rolling/milestones subfolders. Each belongs to its own ID.
                identifier = entry["snapshot_id"]
                binary = self._artifact_path(entry["workbook_file"])
                if (binary.suffix.casefold() not in _ALLOWED_WORKBOOK_EXTENSIONS or
                        not (binary.stem == identifier or binary.stem.startswith(identifier + "_"))):
                    raise ValueError(f"Invalid workbook artifact for snapshot {identifier}")
                if entry.get("vba_source_dir"):
                    directory = self._artifact_path(entry["vba_source_dir"])
                    if directory != binary.with_name(binary.stem + "_vba"):
                        raise ValueError(f"Invalid VBA artifact for snapshot {identifier}")
            return sorted(entries, key=_snapshot_order)

    def _save_log(self, entries: SnapshotLog):
        with self._lock():
            os.makedirs(self.snapshots_dir, exist_ok=True)
            entries.sort(key=_snapshot_order)
            temp_path = f"{self._log_path}.{os.getpid()}.tmp"
            try:
                with open(temp_path, "w", encoding="utf-8") as handle:
                    json.dump(entries, handle, indent=2)
                    handle.flush()
                    os.fsync(handle.fileno())
                os.replace(temp_path, self._log_path)
            finally:
                if os.path.exists(temp_path):
                    os.remove(temp_path)

    def _check_source_location(self):
        snapshots = Path(self.snapshots_dir).resolve()
        source = Path(self.vba_source_dir).resolve()
        if snapshots.is_relative_to(source) or source.is_relative_to(snapshots):
            raise ValueError("Snapshot and VBA source directories must have separate trees")

    def _artifact_path(self, relative: str) -> Path:
        root = Path(self.snapshots_dir).resolve()
        path = (root / relative).resolve()
        if path == root or not path.is_relative_to(root):
            raise ValueError(f"Snapshot artifact outside the snapshot directory: {relative}")
        return path

    def _delete_snapshot_files(self, entry: dict):
        wb = self._artifact_path(entry["workbook_file"])
        if os.path.exists(wb):
            os.remove(wb)
        vba = entry.get("vba_source_dir")
        if vba:
            vba_path = self._artifact_path(vba)
            if os.path.isdir(vba_path):
                shutil.rmtree(vba_path)
            vba_zip = self._artifact_path(vba + ".zip")
            if os.path.exists(vba_zip):
                os.remove(vba_zip)

    def _hash_file(self, filepath: str) -> str:
        if not os.path.exists(filepath):
            return ""
        h = hashlib.sha256()
        with open(filepath, "rb") as f:
            while chunk := f.read(8192):
                h.update(chunk)
        return h.hexdigest()[:16]

    def _hash_vba_source(self, source_dir: str) -> str:
        h = hashlib.sha256()
        if os.path.isdir(source_dir):
            for root, dirs, files in os.walk(source_dir):
                dirs.sort()
                for fname in sorted(files):
                    if fname.casefold().endswith((".bas", ".cls", ".frm", ".frx", ".dsr", ".dsx", ".json")):
                        full_path = os.path.join(root, fname)
                        rel = os.path.relpath(full_path, source_dir).replace("\\", "/")
                        size = os.path.getsize(full_path)
                        h.update(f"{rel}\0{size}\0".encode("utf-8"))
                        with open(full_path, "rb") as f:
                            while chunk := f.read(8192):
                                h.update(chunk)
        return h.hexdigest()[:16]

    def _diff_directories(self, dir_a: str, dir_b: str) -> str:
        import difflib

        files_a, files_b = set(), set()
        for root, dirs, files in os.walk(dir_a):
            dirs.sort()
            for f in files:
                if f.casefold().endswith((".bas", ".cls", ".frm", ".dsr", ".frx", ".dsx")):
                    files_a.add(os.path.relpath(os.path.join(root, f), dir_a).replace("\\", "/"))
        for root, dirs, files in os.walk(dir_b):
            dirs.sort()
            for f in files:
                if f.casefold().endswith((".bas", ".cls", ".frm", ".dsr", ".frx", ".dsx")):
                    files_b.add(os.path.relpath(os.path.join(root, f), dir_b).replace("\\", "/"))

        output = []
        for fname in sorted(files_a | files_b):
            if fname not in files_a:
                output.append(f"  + ADDED: {fname}")
                continue
            if fname not in files_b:
                output.append(f"  - REMOVED: {fname}")
                continue
            if fname.casefold().endswith((".frx", ".dsx")):
                if self._hash_file(os.path.join(dir_a, fname)) != self._hash_file(os.path.join(dir_b, fname)):
                    output.append(f"  * MODIFIED: {fname} (binary)")
                continue
            a_lines = read_vba_lines(os.path.join(dir_a, fname))
            b_lines = read_vba_lines(os.path.join(dir_b, fname))
            if a_lines != b_lines:
                diff = difflib.unified_diff(a_lines, b_lines,
                                            fromfile=f"snapshot/{fname}",
                                            tofile=f"current/{fname}")
                output.append("".join(diff))

        return "\n".join(output) if output else "No differences found"
