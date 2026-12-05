"""Run one explicit xlvbatools test tier with reliable captured output."""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK_FACTORY = ROOT / "tests" / "_workbook_factory.py"

SUITE_MARKERS: dict[str, str | None] = {
    "fast": None,
    "unit": "unit",
    "integration": "integration",
    "excel-smoke": "excel and smoke",
    "excel": "excel and not stress",
    "stress": "excel and stress",
    "excel-all": "excel",
    "distribution": "distribution",
    "external": "external",
    "all": "not external",
}

PARALLEL_ELIGIBLE_SUITES = frozenset({"excel", "stress", "excel-all", "all"})

# Tests that show an Excel window or capture pixels via PrintWindow/DWM must
# stay in a single serial lane so visible Excel windows never contend on desktop
# z-order or focus.
DESKTOP_UI_PREFIXES = (
    "tests/test_native_capture_live.py::",
    "tests/test_gridlines_live.py::",
    "tests/test_dumper.py::test_combined_range_data_and_screenshot_share_one_clean_session",
    "tests/test_workflow_live.py::test_live_workflow_shares_one_excel_session_and_discards_without_save",
    "tests/test_workflow_live.py::test_screenshot_repaints_after_macro_and_restores_screen_updating",
)

CRASH_SIGNATURES = (
    "Windows fatal exception",
    "0x800706ba",
    "0x80010108",
)

NODE_WEIGHT_HINTS: tuple[tuple[str, int], ...] = (
    ("test_fifty_project_runs_retain_progress_and_cleanup", 50),
    ("test_twenty_five_live_workflows_leave_no_process_or_finalizer_diagnostics", 40),
    ("test_open_error_releases_dispatch_proxies_before_quit[repeated]", 25),
    ("test_session_com_cases_finish_in_one_interpreter", 20),
    ("test_repeated_valid_and_invalid_compile_runs_clean_up_owned_processes", 18),
    ("test_repeated_formula_formatting_and_macro_sessions", 15),
    ("test_project_vba_round_trip_uses_clean_sequential_workers", 12),
    ("test_source_operations_never_execute_workbook_startup_code", 10),
    ("test_userform_controls_survive_extract_and_inject", 10),
    ("test_live_lint_rejects_duplicate_declaration_and_closes_cleanly", 8),
    ("test_timeout_preserves_unrelated_excel", 8),
    ("test_live_workflow_timeout_retains_step_progress_and_does_not_replay", 8),
)


def build_pytest_arguments(
    suite: str,
    *,
    external_workbooks: tuple[str, ...] = (),
    coverage: bool = False,
    extra: tuple[str, ...] = (),
    skip_distribution: bool = False,
) -> list[str]:
    if suite not in SUITE_MARKERS:
        raise ValueError(f"Unknown test suite: {suite}")
    if suite == "external" and not external_workbooks:
        raise ValueError("external suite requires --external-workbook PATH")
    if external_workbooks and suite != "external":
        raise ValueError("--external-workbook is valid only for the external suite")
    if skip_distribution and suite != "all":
        raise ValueError("--skip-distribution is valid only for the all suite")

    arguments = ["-m", "pytest"]
    marker = SUITE_MARKERS[suite]
    if skip_distribution and marker is not None:
        marker = f"{marker} and not distribution"
    if marker is not None:
        arguments.extend(("-m", marker))
    if suite == "external":
        # An explicit test path lets pytest load tests/conftest.py and register
        # --external-workbook during its initial command-line parse.
        arguments.append("tests/test_external_workbook.py")
    if coverage:
        arguments.extend((
            "--cov=xlvbatools",
            "--cov-report=term-missing",
            "--cov-fail-under=60",
        ))
    for workbook in external_workbooks:
        arguments.extend(("--external-workbook", str(Path(workbook).resolve())))
    arguments.extend(extra)
    return arguments


def is_desktop_ui_node(node_id: str) -> bool:
    normalized = node_id.replace("\\", "/")
    return normalized.startswith(DESKTOP_UI_PREFIXES)


def _node_weight(node_id: str) -> int:
    for hint, weight in NODE_WEIGHT_HINTS:
        if hint in node_id:
            return weight
    return 4


def partition_live_nodes(
    node_ids: list[str],
    workers: int,
) -> dict[str, list[str]]:
    """Partition live Excel test nodes into one serial UI lane and headless lanes."""
    if workers < 1:
        raise ValueError("workers must be >= 1")

    ui_nodes = [node for node in node_ids if is_desktop_ui_node(node)]
    headless_nodes = [node for node in node_ids if not is_desktop_ui_node(node)]

    lanes: dict[str, list[str]] = {}
    if ui_nodes:
        lanes["desktop_ui"] = ui_nodes

    headless_lane_count = max(1, workers - (1 if ui_nodes else 0))
    if headless_nodes:
        buckets: list[list[str]] = [[] for _ in range(min(headless_lane_count, len(headless_nodes)))]
        loads = [0] * len(buckets)
        for node in sorted(headless_nodes, key=_node_weight, reverse=True):
            target = min(range(len(buckets)), key=loads.__getitem__)
            buckets[target].append(node)
            loads[target] += _node_weight(node)
        for index, bucket in enumerate(buckets, start=1):
            lanes[f"headless-{index}"] = bucket

    return lanes


def _collect_node_ids(marker: str, extra: tuple[str, ...], env: dict[str, str]) -> list[str]:
    command = [
        sys.executable, "-m", "pytest",
        "-o", "addopts=",
        "-m", marker,
        "--collect-only", "-q",
        *extra,
    ]
    completed = subprocess.run(
        command,
        cwd=ROOT,
        env=env,
        capture_output=True,
        text=True,
        check=False,
    )
    if completed.returncode not in {0, 5}:
        raise RuntimeError(
            f"pytest collection failed (exit {completed.returncode}):\n"
            f"{completed.stdout}\n{completed.stderr}"
        )
    return [
        line.strip()
        for line in completed.stdout.splitlines()
        if "::" in line and not line.startswith((" ", "=", "<"))
    ]


def _prebuild_fixture_batch(fixture_dir: Path, env: dict[str, str]) -> tuple[int, str, float]:
    started = time.monotonic()
    with tempfile.TemporaryFile(mode="w+", encoding="utf-8", errors="replace") as log:
        completed = subprocess.run(
            [
                sys.executable,
                "-X",
                "faulthandler",
                str(WORKBOOK_FACTORY),
                "--batch-dir",
                str(fixture_dir),
            ],
            cwd=ROOT,
            env=env,
            stdout=log,
            stderr=subprocess.STDOUT,
            timeout=180,
        )
        log.seek(0)
        transcript = log.read()
    return completed.returncode, transcript, time.monotonic() - started


def _run_lane(
    name: str,
    arguments: list[str],
    env: dict[str, str],
    *,
    scan_crash_signatures: bool,
    start_delay: float = 0.0,
) -> tuple[str, int, str, float, list[str]]:
    if start_delay > 0:
        time.sleep(start_delay)
    started = time.monotonic()
    with tempfile.TemporaryFile(mode="w+", encoding="utf-8", errors="replace") as log:
        completed = subprocess.run(
            [sys.executable, "-X", "faulthandler", *arguments],
            cwd=ROOT,
            env=env,
            stdout=log,
            stderr=subprocess.STDOUT,
        )
        log.seek(0)
        transcript = log.read()
    elapsed = time.monotonic() - started
    found_signatures = (
        [sig for sig in CRASH_SIGNATURES if sig in transcript]
        if scan_crash_signatures
        else []
    )
    return name, completed.returncode, transcript, elapsed, found_signatures


def _run_parallel_suite(
    options: argparse.Namespace,
    extra: tuple[str, ...],
    env: dict[str, str],
) -> tuple[int, str]:
    overall_start = time.monotonic()
    sections: list[str] = []

    live_marker = {
        "excel": "excel and not stress",
        "stress": "excel and stress",
        "excel-all": "excel",
        "all": "excel",
    }[options.suite]
    live_nodes = _collect_node_ids(live_marker, extra, env)
    lanes = partition_live_nodes(live_nodes, options.workers)

    offline_marker: str | None = None
    if options.suite == "all":
        offline_marker = "not excel and not external"
        if options.skip_distribution:
            offline_marker = f"{offline_marker} and not distribution"

    temp_fixture_dir: tempfile.TemporaryDirectory[str] | None = None
    try:
        if options.fixture_dir is not None:
            fixture_dir = options.fixture_dir.resolve()
            fixture_dir.mkdir(parents=True, exist_ok=True)
        elif env.get("XLVBA_FIXTURE_DIR"):
            fixture_dir = Path(env["XLVBA_FIXTURE_DIR"]).resolve()
            fixture_dir.mkdir(parents=True, exist_ok=True)
        else:
            temp_fixture_dir = tempfile.TemporaryDirectory(prefix="xlvba-fixtures-")
            fixture_dir = Path(temp_fixture_dir.name)

        offline_result: tuple[int, str, float, list[str]] | None = None
        if offline_marker is not None or (live_nodes and sys.platform == "win32"):
            # Overlap offline tests with the single fixture-batch build so
            # offline CPU load finishes before the parallel Excel lanes start.
            with ThreadPoolExecutor(max_workers=2) as prep_pool:
                batch_future = (
                    prep_pool.submit(_prebuild_fixture_batch, fixture_dir, env)
                    if live_nodes and sys.platform == "win32"
                    else None
                )
                offline_future = None
                if offline_marker is not None:
                    offline_args = ["-m", "pytest", "-m", offline_marker]
                    if options.coverage:
                        offline_args.extend((
                            "--cov=xlvbatools",
                            "--cov-report=term-missing",
                            "--cov-fail-under=60",
                        ))
                    offline_args.extend(extra)
                    offline_future = prep_pool.submit(
                        _run_lane, "offline", offline_args, env,
                        scan_crash_signatures=False,
                    )
                if offline_future is not None:
                    _, off_rc, off_log, off_elapsed, off_sigs = offline_future.result()
                    offline_result = (off_rc, off_log, off_elapsed, off_sigs)
                if batch_future is not None:
                    rc, batch_log, batch_elapsed = batch_future.result()
                    sections.append(
                        f"=== fixture-batch ({batch_elapsed:.1f}s, exit={rc}) ===\n"
                        f"{batch_log.rstrip()}\n"
                    )
                    if rc != 0:
                        return rc, "\n".join(sections)

        lane_env = dict(env)
        lane_env["XLVBA_FIXTURE_DIR"] = str(fixture_dir)

        lane_specs: list[tuple[str, list[str], bool]] = []
        for lane_name, nodes in lanes.items():
            # Keep -m matching the live suite so conftest markers stay aligned
            # while explicit node IDs target only this lane's slice.
            lane_args = [
                "-m", "pytest",
                "-m", live_marker,
                "--xlvba-fixture-dir", str(fixture_dir),
                *nodes,
                *extra,
            ]
            lane_specs.append((lane_name, lane_args, True))

        if not lane_specs and offline_result is None:
            return 5, "No tests collected.\n"

        results: dict[str, tuple[int, str, float, list[str]]] = {}
        if offline_result is not None:
            results["offline"] = offline_result

        if lane_specs:
            # Stagger live Excel lane launches slightly so multiple EXCEL.EXE
            # processes do not contend on Office's startup service lock at t=0.
            with ThreadPoolExecutor(max_workers=len(lane_specs)) as pool:
                futures = [
                    pool.submit(
                        _run_lane,
                        name,
                        args,
                        lane_env,
                        scan_crash_signatures=scan,
                        start_delay=index * 1.5,
                    )
                    for index, (name, args, scan) in enumerate(lane_specs)
                ]
                for future in as_completed(futures):
                    name, rc, transcript, elapsed, signatures = future.result()
                    results[name] = (rc, transcript, elapsed, signatures)

        exit_code = 0
        ordered_names = (["offline"] if offline_result is not None else []) + [
            name for name, _, _ in lane_specs
        ]
        summary_lines = ["=== parallel lane summary ==="]
        for name in ordered_names:
            rc, transcript, elapsed, signatures = results[name]
            if rc != 0 or signatures:
                exit_code = rc if rc != 0 else 1
            sig_note = f" CRASH_SIGNATURES={signatures}" if signatures else ""
            summary_lines.append(f"  {name}: exit={rc} elapsed={elapsed:.1f}s{sig_note}")
            sections.append(
                f"=== lane {name} ({elapsed:.1f}s, exit={rc}) ===\n{transcript.rstrip()}\n"
            )
        total_elapsed = time.monotonic() - overall_start
        summary_lines.append(f"  total_wall_seconds={total_elapsed:.1f}s")
        sections.append("\n".join(summary_lines) + "\n")
        return exit_code, "\n".join(sections)
    finally:
        if temp_fixture_dir is not None:
            temp_fixture_dir.cleanup()


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Run an explicit xlvbatools test tier. Live-suite output is routed "
            "through a seekable file so Excel cannot retain a console pipe."
        ),
    )
    parser.add_argument(
        "suite",
        nargs="?",
        default="fast",
        choices=tuple(SUITE_MARKERS),
    )
    parser.add_argument("--external-workbook", action="append", default=[])
    parser.add_argument("--coverage", action="store_true")
    parser.add_argument(
        "--workers",
        type=int,
        default=1,
        help="parallel Excel lanes for excel/stress/excel-all/all suites (default: 1)",
    )
    parser.add_argument(
        "--profile",
        choices=("soak", "release"),
        default=None,
        help="stress iteration budget: soak (50/25/10) or release (10/5/5)",
    )
    parser.add_argument(
        "--fixture-dir",
        type=Path,
        default=None,
        help="reuse pre-built disposable Excel workbook templates from DIR",
    )
    parser.add_argument(
        "--wheel-path",
        type=Path,
        default=None,
        help="reuse a pre-built xlvbatools wheel in distribution tests",
    )
    parser.add_argument(
        "--skip-distribution",
        action="store_true",
        help="exclude distribution tests when running the all suite",
    )
    parser.add_argument(
        "--log-file",
        type=Path,
        help="also persist captured pytest output and the final exit code",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _parser()
    options, passthrough = parser.parse_known_args(argv)
    if options.workers < 1:
        parser.error("--workers must be >= 1")
    extra = tuple(passthrough)
    if extra[:1] == ("--",):
        extra = extra[1:]

    try:
        arguments = build_pytest_arguments(
            options.suite,
            external_workbooks=tuple(options.external_workbook),
            coverage=options.coverage,
            extra=extra,
            skip_distribution=options.skip_distribution,
        )
    except ValueError as error:
        parser.error(str(error))

    env = dict(os.environ)
    if options.profile is not None:
        env["XLVBA_STRESS_PROFILE"] = options.profile
    if options.fixture_dir is not None:
        env["XLVBA_FIXTURE_DIR"] = str(options.fixture_dir.resolve())
    if options.wheel_path is not None:
        env["XLVBA_WHEEL_PATH"] = str(options.wheel_path.resolve())

    use_parallel = (
        options.workers > 1
        and options.suite in PARALLEL_ELIGIBLE_SUITES
    )

    if use_parallel:
        returncode, transcript = _run_parallel_suite(options, extra, env)
        full_output = f"{transcript}\nTEST_RUNNER_EXIT_CODE={returncode}\n"
        if options.log_file is not None:
            log_file = options.log_file.resolve()
            log_file.parent.mkdir(parents=True, exist_ok=True)
            log_file.write_text(full_output, encoding="utf-8", errors="replace")
        sys.stdout.write(full_output)
        sys.stdout.flush()
        return returncode

    if options.log_file is not None:
        log_file = options.log_file.resolve()
        log_file.parent.mkdir(parents=True, exist_ok=True)
        output_context = log_file.open(
            "w+", encoding="utf-8", errors="replace",
        )
    else:
        output_context = tempfile.TemporaryFile(
            mode="w+", encoding="utf-8", errors="replace",
        )

    with output_context as output:
        completed = subprocess.run(
            [sys.executable, *arguments],
            cwd=ROOT,
            env=env,
            stdout=output,
            stderr=subprocess.STDOUT,
        )
        output.write(f"\nTEST_RUNNER_EXIT_CODE={completed.returncode}\n")
        output.flush()
        output.seek(0)
        transcript = output.read()
        sys.stdout.write(transcript)
        sys.stdout.flush()
    return completed.returncode


if __name__ == "__main__":
    sys.exit(main())
