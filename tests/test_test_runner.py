"""Unit contract for the repository's explicit test-tier runner."""

import pytest

from scripts.test import build_pytest_arguments


pytestmark = pytest.mark.unit


def test_fast_suite_relies_on_safe_pytest_default():
    assert build_pytest_arguments("fast") == ["-m", "pytest"]


@pytest.mark.parametrize(
    ("suite", "expression"),
    [
        ("excel-smoke", "excel and smoke"),
        ("excel", "excel and not stress"),
        ("stress", "excel and stress"),
        ("distribution", "distribution"),
        ("all", "not external"),
    ],
)
def test_named_suite_maps_to_one_marker_expression(suite, expression):
    assert build_pytest_arguments(suite) == ["-m", "pytest", "-m", expression]


def test_external_suite_requires_and_resolves_explicit_workbook(tmp_path):
    workbook = tmp_path / "Model.xlsm"
    arguments = build_pytest_arguments(
        "external", external_workbooks=(str(workbook),),
    )
    assert arguments == [
        "-m", "pytest", "-m", "external",
        "tests/test_external_workbook.py",
        "--external-workbook", str(workbook.resolve()),
    ]


def test_external_workbook_is_rejected_for_library_suites():
    with pytest.raises(ValueError, match="only for the external suite"):
        build_pytest_arguments("fast", external_workbooks=("Model.xlsm",))


def test_coverage_and_extra_arguments_are_forwarded():
    arguments = build_pytest_arguments(
        "unit", coverage=True, extra=("-q", "tests/test_results.py"),
    )
    assert arguments == [
        "-m", "pytest", "-m", "unit",
        "--cov=xlvbatools",
        "--cov-report=term-missing",
        "--cov-fail-under=60",
        "-q",
        "tests/test_results.py",
    ]


def test_skip_distribution_is_restricted_to_all_suite():
    assert build_pytest_arguments("all", skip_distribution=True) == [
        "-m", "pytest", "-m", "not external and not distribution",
    ]
    with pytest.raises(ValueError, match="only for the all suite"):
        build_pytest_arguments("excel", skip_distribution=True)


def test_partition_live_nodes_isolates_desktop_ui_and_balances_headless():
    from scripts.test import is_desktop_ui_node, partition_live_nodes

    nodes = [
        "tests/test_native_capture_live.py::test_native_pixels_and_overlay_edges_are_exact_for_cropped_hidden_ranges",
        "tests/test_gridlines_live.py::test_live_gridlines_respect_formatting_and_restore_the_saved_view[True]",
        "tests/test_project.py::test_live_lint_conclusively_compiles_valid_minimal_workbook",
        "tests/test_sequential_com.py::test_fifty_project_runs_retain_progress_and_cleanup",
        "tests/test_workflow_live.py::test_twenty_five_live_workflows_leave_no_process_or_finalizer_diagnostics",
    ]
    assert is_desktop_ui_node(nodes[0]) is True
    assert is_desktop_ui_node(nodes[2]) is False

    lanes = partition_live_nodes(nodes, workers=3)
    assert set(lanes) == {"desktop_ui", "headless-1", "headless-2"}
    assert len(lanes["desktop_ui"]) == 2
    assert (
        "tests/test_sequential_com.py::test_fifty_project_runs_retain_progress_and_cleanup"
        in lanes["headless-1"]
    )
    assert (
        "tests/test_workflow_live.py::test_twenty_five_live_workflows_leave_no_process_or_finalizer_diagnostics"
        in lanes["headless-2"]
    )


def test_qualify_parser_defaults():
    from scripts.qualify import _parser

    args = _parser().parse_args([])
    assert args.profile == "soak"
    assert args.workers == 3
    assert "3.11" in args.pythons and "3.15" in args.pythons
