"""Suite taxonomy plus offline and disposable-workbook fixtures."""

import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

import pytest


ROOT = Path(__file__).resolve().parents[1]
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
WORKBOOK_FACTORY = Path(__file__).resolve().parent / "_workbook_factory.py"

# Every collected test belongs to exactly one execution tier. Secondary
# markers describe scheduling only. This collection-time invariant prevents a
# live Excel test from silently entering the default fast suite.
PRIMARY_TEST_TIERS = frozenset({
    "unit", "integration", "excel", "distribution", "external",
})
FIXTURE_TO_KIND: dict[str, str] = {
    "minimal_workbook": "minimal",
    "runtime_error_workbook": "runtime",
    "compile_error_workbook": "compile_error",
    "duplicate_declaration_workbook": "duplicate_declaration",
    "startup_event_workbook": "startup_event",
    "userform_workbook": "userform",
    "qualified_lint_workbook": "qualified_lint",
    "rich_text_workbook": "rich_text",
    "date_currency_workbook": "date_currency",
    "gridlines_true_workbook": "gridlines_true",
    "gridlines_false_workbook": "gridlines_false",
}
KIND_TO_FILENAME: dict[str, str] = {
    "minimal": "minimal.xlsm",
    "runtime": "runtime_error.xlsm",
    "compile_error": "compile_error.xlsm",
    "duplicate_declaration": "duplicate_declaration.xlsm",
    "startup_event": "startup_event.xlsm",
    "userform": "userform.xlsm",
    "qualified_lint": "qualified_lint.xlsm",
    "rich_text": "rich_text.xlsm",
    "date_currency": "date_currency.xlsm",
    "gridlines_true": "gridlines_true.xlsm",
    "gridlines_false": "gridlines_false.xlsm",
}
LIVE_EXCEL_FIXTURES = frozenset(FIXTURE_TO_KIND)
SMOKE_EXCEL_FIXTURES = frozenset({"minimal_workbook"})


def pytest_addoption(parser):
    parser.addoption(
        "--external-workbook",
        action="append",
        default=[],
        metavar="PATH",
        help=(
            "explicit downstream workbook for the opt-in external acceptance "
            "suite; may be repeated"
        ),
    )
    parser.addoption(
        "--xlvba-fixture-dir",
        default=None,
        metavar="DIR",
        help="reuse pre-built disposable Excel workbook templates from DIR",
    )
    parser.addoption(
        "--wheel-path",
        default=None,
        metavar="PATH",
        help="reuse a pre-built xlvbatools wheel in distribution tests",
    )
    parser.addoption(
        "--stress-profile",
        choices=("soak", "release"),
        default=None,
        help="stress iteration budget: soak (full 50/25/10) or release (10/5/5)",
    )


def pytest_configure(config):
    fixture_dir = config.getoption("--xlvba-fixture-dir")
    if fixture_dir:
        os.environ["XLVBA_FIXTURE_DIR"] = str(Path(fixture_dir).resolve())
    wheel_path = config.getoption("--wheel-path")
    if wheel_path:
        os.environ["XLVBA_WHEEL_PATH"] = str(Path(wheel_path).resolve())
    stress_profile = config.getoption("--stress-profile")
    if stress_profile:
        os.environ["XLVBA_STRESS_PROFILE"] = stress_profile


def get_stress_profile() -> str:
    profile = os.environ.get("XLVBA_STRESS_PROFILE", "soak").strip().lower()
    return profile if profile in {"soak", "release"} else "soak"


@pytest.hookimpl(tryfirst=True)
def pytest_collection_modifyitems(items):
    errors = []
    for item in items:
        tiers = sorted(
            marker for marker in PRIMARY_TEST_TIERS
            if item.get_closest_marker(marker) is not None
        )
        if len(tiers) != 1:
            errors.append(
                f"{item.nodeid}: expected exactly one primary test tier, got {tiers}"
            )
            continue
        tier = tiers[0]
        if item.get_closest_marker("stress") is not None and tier != "excel":
            errors.append(f"{item.nodeid}: stress tests must belong to the excel tier")
        if item.get_closest_marker("smoke") is not None:
            if tier != "excel":
                errors.append(f"{item.nodeid}: smoke tests must belong to the excel tier")
            if item.get_closest_marker("stress") is not None:
                errors.append(f"{item.nodeid}: smoke and stress are mutually exclusive")
            expensive_fixtures = (
                LIVE_EXCEL_FIXTURES.difference(SMOKE_EXCEL_FIXTURES)
                .intersection(item.fixturenames)
            )
            if expensive_fixtures:
                errors.append(
                    f"{item.nodeid}: smoke test uses heavyweight fixtures "
                    f"{sorted(expensive_fixtures)}"
                )
        if LIVE_EXCEL_FIXTURES.intersection(item.fixturenames) and tier != "excel":
            errors.append(
                f"{item.nodeid}: live Excel fixture is not isolated in the excel tier"
            )
    if errors:
        raise pytest.UsageError("Invalid test taxonomy:\n" + "\n".join(errors))


def _build_workbook_batch(batch_dir: Path, kinds: tuple[str, ...]) -> None:
    """Build all needed templates in one child Excel process."""
    if sys.platform != "win32":
        pytest.skip("Live Excel tests require Windows")
    if not kinds:
        return

    command = [
        sys.executable,
        "-X",
        "faulthandler",
        str(WORKBOOK_FACTORY),
        "--batch-dir",
        str(batch_dir),
        "--kinds",
        ",".join(kinds),
    ]
    with tempfile.TemporaryFile(mode="w+", encoding="utf-8", errors="replace") as log:
        try:
            completed = subprocess.run(
                command,
                cwd=ROOT,
                stdout=log,
                stderr=subprocess.STDOUT,
                timeout=180,
            )
        except subprocess.TimeoutExpired:
            pytest.fail(
                f"Timed out while creating Excel fixtures ({', '.join(kinds)})"
            )
        log.seek(0)
        output_text = log.read()

    missing = [
        KIND_TO_FILENAME[kind]
        for kind in kinds
        if not (batch_dir / KIND_TO_FILENAME[kind]).is_file()
    ]
    if completed.returncode != 0 or missing:
        pytest.fail(
            f"Could not create Excel fixtures {missing} (exit "
            f"{completed.returncode}):\n{output_text}"
        )


def _ensure_template(template_dir: Path, kind: str) -> Path:
    path = template_dir / KIND_TO_FILENAME[kind]
    if not path.is_file():
        _build_workbook_batch(template_dir, (kind,))
    return path


@pytest.fixture(scope="session")
def _workbook_template_dir(request, tmp_path_factory) -> Path:
    if sys.platform != "win32":
        pytest.skip("Live Excel tests require Windows")

    configured = (
        request.config.getoption("--xlvba-fixture-dir")
        or os.environ.get("XLVBA_FIXTURE_DIR")
    )
    if configured:
        template_dir = Path(configured).resolve()
        template_dir.mkdir(parents=True, exist_ok=True)
    else:
        template_dir = tmp_path_factory.mktemp("excel_templates")

    needed_kinds: list[str] = []
    seen: set[str] = set()
    for item in request.session.items:
        for name in item.fixturenames:
            kind = FIXTURE_TO_KIND.get(name)
            if kind is not None and kind not in seen:
                seen.add(kind)
                needed_kinds.append(kind)

    missing_kinds = tuple(
        kind
        for kind in needed_kinds
        if not (template_dir / KIND_TO_FILENAME[kind]).is_file()
    )
    if missing_kinds:
        _build_workbook_batch(template_dir, missing_kinds)
    return template_dir


def _copy_template(template_dir: Path, kind: str, tmp_path: Path) -> str:
    source = _ensure_template(template_dir, kind)
    destination = tmp_path / KIND_TO_FILENAME[kind]
    shutil.copy2(source, destination)
    return str(destination)


@pytest.fixture
def fixtures_dir():
    return str(FIXTURES_DIR)


@pytest.fixture
def minimal_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "minimal", tmp_path)


@pytest.fixture
def runtime_error_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "runtime", tmp_path)


@pytest.fixture
def compile_error_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "compile_error", tmp_path)


@pytest.fixture
def duplicate_declaration_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "duplicate_declaration", tmp_path)


@pytest.fixture
def userform_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "userform", tmp_path)


@pytest.fixture
def qualified_lint_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "qualified_lint", tmp_path)


@pytest.fixture
def startup_event_workbook(_workbook_template_dir, tmp_path):
    path = _copy_template(_workbook_template_dir, "startup_event", tmp_path)
    marker = tmp_path / "workbook_open_ran.txt"
    return path, marker


@pytest.fixture
def rich_text_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "rich_text", tmp_path)


@pytest.fixture
def date_currency_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "date_currency", tmp_path)


@pytest.fixture
def gridlines_true_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "gridlines_true", tmp_path)


@pytest.fixture
def gridlines_false_workbook(_workbook_template_dir, tmp_path):
    return _copy_template(_workbook_template_dir, "gridlines_false", tmp_path)


@pytest.fixture
def temp_vba_source(tmp_path):
    vba_dir = tmp_path / "vba_source"
    (vba_dir / "modules").mkdir(parents=True)
    (vba_dir / "classes").mkdir(parents=True)
    (vba_dir / "sheets").mkdir(parents=True)
    return vba_dir


@pytest.fixture
def sample_bas_file(temp_vba_source):
    content = '''Attribute VB_Name = "modTest"
Option Explicit

Public Sub TestSub()
    Dim x As Double
    x = 42.0
    Debug.Print x
End Sub

Public Function TestFunc(ByVal a As Long) As Long
    TestFunc = a * 2
End Function
'''
    path = temp_vba_source / "modules" / "modTest.bas"
    path.write_text(content, encoding="utf-8")
    return path


@pytest.fixture
def sample_cls_file(temp_vba_source):
    content = '''VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Value As Double

Public Property Get Value() As Double
    Value = m_Value
End Property

Public Property Let Value(ByVal newValue As Double)
    m_Value = newValue
End Property
'''
    path = temp_vba_source / "classes" / "clsTest.cls"
    path.write_text(content, encoding="utf-8")
    return path
