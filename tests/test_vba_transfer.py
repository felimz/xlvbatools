"""Source transfer failures must preserve both the workbook and existing exports."""

import json
from pathlib import Path
from types import SimpleNamespace

import pytest

from xlvbatools.vba.extractor import extract_all
from xlvbatools.vba.injector import inject_all


@pytest.mark.unit
def test_incomplete_export_preserves_previous_tree(tmp_path):
    def fail_export(_):
        raise OSError("export unavailable")

    target = tmp_path / "source"
    (target / "modules").mkdir(parents=True)
    module = target / "modules/First.bas"
    module.write_bytes(b"old module")
    manifest = target / "manifest.json"
    manifest.write_bytes(b"old manifest")
    components = [
        SimpleNamespace(Name="First", Type=1, Export=lambda path: Path(path).write_bytes(b"new module")),
        SimpleNamespace(Name="Second", Type=1, Export=fail_export),
    ]
    session = SimpleNamespace(vb_project=SimpleNamespace(VBComponents=components))
    with pytest.raises(RuntimeError, match="Second: export unavailable"):
        extract_all("book.xlsm", str(target), _session=session)
    assert module.read_bytes() == b"old module"
    assert manifest.read_bytes() == b"old manifest"


@pytest.mark.unit
def test_document_export_has_one_crlf_after_last_line(tmp_path):
    code = SimpleNamespace(CountOfLines=2, Lines=lambda *_: "Sub A()\r\nEnd Sub")
    document = SimpleNamespace(Name="Sheet1", Type=100, CodeModule=code)
    session = SimpleNamespace(vb_project=SimpleNamespace(VBComponents=[document]))
    extract_all("book.xlsm", str(tmp_path), _session=session)
    assert (tmp_path / "sheets/Sheet1.bas").read_bytes() == b"Sub A()\r\nEnd Sub\r\n"


@pytest.mark.unit
@pytest.mark.parametrize("dry_run", [False, True])
def test_missing_manifest_component_fails_before_injection(tmp_path, dry_run):
    component = {"name": "Main", "type_code": 1, "type_name": "standard_module",
                 "file": "modules/Main.bas"}
    (tmp_path / "manifest.json").write_text(json.dumps({"components": [component]}))
    with pytest.raises(FileNotFoundError, match="Main"):
        inject_all("book.xlsm", str(tmp_path), dry_run=dry_run)


@pytest.mark.unit
def test_form_missing_its_binary_resource_keeps_original_component(tmp_path):
    from xlvbatools.vba.injector import _inject_importable_module

    path = tmp_path / "Panel.frm"
    path.write_text('VERSION 5.00\nBegin Panel\n OleObjectBlob = "Panel.frx":0000\nEnd\n')
    with pytest.raises(FileNotFoundError, match="Panel.frx"):
        _inject_importable_module(None, "Panel", str(path), 3)
