"""Public snapshot-service contract tests."""

from dataclasses import FrozenInstanceError

import pytest


def _service(tmp_path):
    from xlvbatools import SnapshotService

    workbook = tmp_path / "book.xlsm"
    workbook.write_bytes(b"workbook")
    source = tmp_path / "vba_source" / "modules"
    source.mkdir(parents=True)
    (source / "modMain.bas").write_text(
        "Public Sub Main()\nEnd Sub\n",
        encoding="utf-8",
    )
    return SnapshotService(
        workbook,
        tmp_path / "vba_source",
        tmp_path / "snapshots",
        rolling_limit=3,
    )


@pytest.mark.unit
def test_snapshot_service_returns_immutable_records(tmp_path):
    service = _service(tmp_path)

    record = service.create("baseline")

    assert service.info(record) == record
    assert service.list() == (record,)
    with pytest.raises(FrozenInstanceError):
        record.description = "changed"

    payload = record.to_dict()
    payload["description"] = "changed"
    assert record.description == "baseline"


@pytest.mark.unit
def test_snapshot_service_restores_records_and_raises_typed_not_found(tmp_path):
    from xlvbatools import SnapshotNotFoundError

    service = _service(tmp_path)
    record = service.create("baseline")
    workbook = tmp_path / "book.xlsm"
    workbook.write_bytes(b"changed")

    restored = service.restore(record, safety_snapshot=False)

    assert restored == record
    assert workbook.read_bytes() == b"workbook"
    with pytest.raises(SnapshotNotFoundError):
        service.restore("missing", safety_snapshot=False)


@pytest.mark.unit
def test_snapshot_service_validates_prune_limit(tmp_path):
    service = _service(tmp_path)

    with pytest.raises(ValueError, match="at least one"):
        service.prune(keep=0)


@pytest.mark.unit
def test_snapshot_service_translates_corrupt_metadata_to_public_error(tmp_path):
    from xlvbatools import SnapshotError

    service = _service(tmp_path)
    snapshots = tmp_path / "snapshots"
    snapshots.mkdir()
    (snapshots / "snapshot_log.json").write_text("not json", encoding="utf-8")

    with pytest.raises(SnapshotError, match="Could not list snapshot data"):
        service.list()


@pytest.mark.unit
def test_restore_oldest_at_capacity_preserves_current_state_in_safety_copy(tmp_path):
    service = _service(tmp_path)
    workbook = tmp_path / "book.xlsm"
    module = tmp_path / "vba_source/modules/modMain.bas"
    oldest = service.create("baseline")
    service.create("second")
    service.create("third")
    workbook.write_bytes(b"current")
    module.write_text("current source")

    assert service.restore(oldest) == oldest
    assert workbook.read_bytes() == b"workbook"
    assert module.read_text().startswith("Public Sub Main()")
    safety = service.info("latest")
    assert "auto-safety" in safety.description
    service.restore(safety, safety_snapshot=False)
    assert workbook.read_bytes() == b"current"
    assert module.read_text() == "current source"


@pytest.mark.unit
@pytest.mark.parametrize("damage", ["missing archive", "corrupt archive", "changed workbook"])
def test_damaged_snapshot_leaves_live_workbook_and_source_intact(tmp_path, damage):
    from xlvbatools import SnapshotError

    service = _service(tmp_path)
    checkpoint = service.create()
    snapshots = tmp_path / "snapshots"
    archive = snapshots / (checkpoint.vba_source_dir + ".zip")
    if damage == "missing archive":
        archive.unlink()
    elif damage == "corrupt archive":
        archive.write_bytes(b"incomplete zip")
    else:
        (snapshots / checkpoint.workbook_file).write_bytes(b"wrong workbook")
    workbook = tmp_path / "book.xlsm"
    workbook.write_bytes(b"current")
    module = tmp_path / "vba_source/modules/modMain.bas"
    module.write_text("current source")

    with pytest.raises(SnapshotError):
        service.restore(checkpoint, safety_snapshot=False)
    assert workbook.read_bytes() == b"current"
    assert module.read_text() == "current source"


@pytest.mark.unit
def test_locked_workbook_rolls_back_already_staged_source(tmp_path, monkeypatch):
    import os
    from xlvbatools import SnapshotError

    service = _service(tmp_path)
    checkpoint = service.create()
    module = tmp_path / "vba_source/modules/modMain.bas"
    module.write_text("current source")
    workbook = tmp_path / "book.xlsm"
    workbook.write_bytes(b"current")
    replace = os.replace

    def refuse_workbook(staged, target):
        if target == workbook:
            raise PermissionError("workbook is locked")
        return replace(staged, target)

    monkeypatch.setattr(os, "replace", refuse_workbook)
    with pytest.raises(SnapshotError, match="locked"):
        service.restore(checkpoint, safety_snapshot=False)
    assert workbook.read_bytes() == b"current"
    assert module.read_text() == "current source"


@pytest.mark.unit
def test_shared_service_concurrent_creates_are_distinct(tmp_path):
    from concurrent.futures import ThreadPoolExecutor

    service = _service(tmp_path)
    with ThreadPoolExecutor(max_workers=4) as pool:
        records = list(pool.map(lambda i: service.create(str(i), milestone=True), range(8)))
    assert len({r.snapshot_id for r in records}) == len(records)
    assert set(service.list()) == set(records)


@pytest.mark.unit
def test_failed_metadata_write_keeps_previous_rolling_artifacts(tmp_path, monkeypatch):
    from xlvbatools import SnapshotError

    service = _service(tmp_path)
    old = [service.create(str(i)) for i in range(3)]
    root = tmp_path / "snapshots/rolling"
    before = {p.name: p.read_bytes() for p in root.iterdir()}

    def fail_save(entries):
        raise OSError("disk full")

    monkeypatch.setattr(service._store, "_save_log", fail_save)
    with pytest.raises(SnapshotError, match="disk full"):
        service.create("new")
    assert list(service.list()) == old
    assert {p.name: p.read_bytes() for p in root.iterdir()} == before


@pytest.mark.unit
def test_injection_backup_limit_preserves_manual_checkpoints(tmp_path):
    from xlvbatools.vba.injector import _create_backup

    service = _service(tmp_path)
    manual = service.create("manual")
    for _ in range(2):
        _create_backup(str(tmp_path / "book.xlsm"), str(tmp_path / "vba_source"),
                       limit=1, snapshots_dir=str(tmp_path / "snapshots"))
    assert [r.description for r in service.list()] == ["manual", "pre-injection_backup"]
    assert service.info(manual) == manual


@pytest.mark.unit
def test_legacy_flat_snapshot_restores_unpacked_source(tmp_path):
    import json
    import shutil

    service = _service(tmp_path)
    root = tmp_path / "snapshots"
    root.mkdir()
    identifier = "20260101T120000"
    binary = root / (identifier + ".xlsm")
    binary.write_bytes(b"legacy workbook")
    legacy_dir = root / (identifier + "_vba")
    shutil.copytree(tmp_path / "vba_source", legacy_dir)
    (legacy_dir / "modules/modMain.bas").write_text("legacy source")
    (root / "snapshot_log.json").write_text(json.dumps([{
        "snapshot_id": identifier, "workbook_file": binary.name, "vba_source_dir": legacy_dir.name,
    }]))

    assert service.restore(identifier, safety_snapshot=False).snapshot_id == identifier
    assert (tmp_path / "book.xlsm").read_bytes() == b"legacy workbook"
    assert (tmp_path / "vba_source/modules/modMain.bas").read_text() == "legacy source"


@pytest.mark.unit
def test_restore_missing_workbook_preserves_surviving_edits(tmp_path):
    service = _service(tmp_path)
    checkpoint = service.create("baseline")
    module = tmp_path / "vba_source/modules/modMain.bas"
    module.write_text("surviving edits")
    workbook = tmp_path / "book.xlsm"
    workbook.unlink()

    service.restore(checkpoint)
    assert workbook.read_bytes() == b"workbook"
    assert module.read_text().startswith("Public Sub Main()")
    safety = service.info("latest")
    assert "local source with recovered workbook" in safety.description
    service.restore(safety, safety_snapshot=False)
    assert module.read_text() == "surviving edits"


@pytest.mark.unit
def test_restore_empty_source_archive(tmp_path):
    service = _service(tmp_path)
    modules = tmp_path / "vba_source/modules"
    (modules / "modMain.bas").unlink()
    modules.rmdir()
    checkpoint = service.create()
    modules.mkdir()
    (modules / "new.bas").write_text("Option Explicit")

    service.restore(checkpoint)
    assert list(modules.parent.iterdir()) == []


@pytest.mark.unit
def test_snapshot_service_rejects_nonpositive_retention(tmp_path):
    from xlvbatools import SnapshotService

    with pytest.raises(ValueError, match="at least one"):
        SnapshotService(tmp_path / "a.xlsm", tmp_path / "src", tmp_path / "snap", rolling_limit=0)
