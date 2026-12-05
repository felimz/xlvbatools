"""One-command parallel release qualification runner for xlvbatools."""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time


ROOT = Path(__file__).resolve().parents[1]

PACKAGE_SMOKE_SNIPPET = (
    "import importlib.resources, json; "
    "import xlvbatools; "
    "from xlvbatools import (GridlineOptions, MacroStep, Operation, "
    "OperationRequest, OperationResult, Project, VBAIssue, "
    "WORKFLOW_SCHEMA_VERSION, WorkflowOutput); "
    "print(json.dumps({"
    "'version': xlvbatools.__version__, "
    "'workflow_schema': WORKFLOW_SCHEMA_VERSION, "
    "'agent_template': importlib.resources.files('xlvbatools')"
    ".joinpath('templates/agents/AGENTS.md').is_file()"
    "}))"
)


@dataclass
class StageResult:
    name: str
    returncode: int
    elapsed_seconds: float
    log_path: str
    detail: str = ""

    @property
    def ok(self) -> bool:
        return self.returncode == 0


def _run_logged(
    command: list[str],
    *,
    cwd: Path,
    log_path: Path,
    env: dict[str, str] | None = None,
    timeout: int | None = None,
) -> tuple[int, float]:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    started = time.monotonic()
    with log_path.open("w+", encoding="utf-8", errors="replace") as handle:
        handle.write(f"$ {' '.join(command)}\n\n")
        handle.flush()
        completed = subprocess.run(
            command,
            cwd=cwd,
            env=env,
            stdout=handle,
            stderr=subprocess.STDOUT,
            timeout=timeout,
            check=False,
        )
    return completed.returncode, time.monotonic() - started


def resolve_python_executable(version: str) -> list[str] | None:
    """Resolve a requested Python minor version (e.g. '3.12') on this host."""
    if sys.platform == "win32" and shutil.which("py"):
        probe = subprocess.run(
            ["py", f"-{version}", "-c", "import sys; print(sys.executable)"],
            capture_output=True,
            text=True,
            check=False,
        )
        if probe.returncode == 0 and probe.stdout.strip():
            return [probe.stdout.strip()]
    candidate = shutil.which(f"python{version}")
    if candidate:
        return [candidate]
    current = f"{sys.version_info.major}.{sys.version_info.minor}"
    if version == current:
        return [sys.executable]
    return None


def _build_artifacts(
    output_dir: Path,
    *,
    clean_clone: bool,
) -> tuple[StageResult, Path | None, Path | None]:
    logs_dir = output_dir / "logs"
    dist_dir = output_dir / "dist"
    dist_dir.mkdir(parents=True, exist_ok=True)
    build_source = ROOT

    started = time.monotonic()
    build_log = logs_dir / "build-artifacts.log"
    if clean_clone:
        clone_dir = output_dir / "clean-repo"
        if clone_dir.exists():
            shutil.rmtree(clone_dir)
        rc, _ = _run_logged(
            ["git", "clone", "--no-local", str(ROOT), str(clone_dir)],
            cwd=ROOT,
            log_path=logs_dir / "git-clone.log",
            timeout=120,
        )
        if rc != 0:
            return (
                StageResult(
                    "build", rc, time.monotonic() - started,
                    str(logs_dir / "git-clone.log"), "git clone failed",
                ),
                None,
                None,
            )
        build_source = clone_dir

    rc, _ = _run_logged(
        [
            sys.executable, "-m", "build", "--sdist", "--wheel",
            "--outdir", str(dist_dir), str(build_source),
        ],
        cwd=ROOT,
        log_path=build_log,
        timeout=240,
    )
    if rc != 0:
        return (
            StageResult(
                "build", rc, time.monotonic() - started, str(build_log),
                "python -m build failed",
            ),
            None,
            None,
        )

    wheels = sorted(dist_dir.glob("xlvbatools-*.whl"))
    sdists = sorted(dist_dir.glob("xlvbatools-*.tar.gz"))
    if not wheels or not sdists:
        return (
            StageResult(
                "build", 1, time.monotonic() - started, str(build_log),
                "missing wheel or sdist in dist/",
            ),
            None,
            None,
        )

    twine = shutil.which("twine") or (
        str(Path(sys.executable).parent / ("twine.exe" if sys.platform == "win32" else "twine"))
    )
    if twine and Path(twine).is_file():
        twine_rc, _ = _run_logged(
            [twine, "check", str(wheels[0]), str(sdists[0])],
            cwd=ROOT,
            log_path=logs_dir / "twine-check.log",
            timeout=60,
        )
        if twine_rc != 0:
            return (
                StageResult(
                    "build", twine_rc, time.monotonic() - started,
                    str(logs_dir / "twine-check.log"), "twine check failed",
                ),
                wheels[0],
                sdists[0],
            )

    return (
        StageResult(
            "build", 0, time.monotonic() - started, str(build_log),
            f"{wheels[0].name} + {sdists[0].name}",
        ),
        wheels[0],
        sdists[0],
    )


def _verify_python_version(
    version: str,
    wheel: Path,
    sdist: Path,
    output_dir: Path,
    *,
    allow_missing: bool,
) -> StageResult:
    logs_dir = output_dir / "logs"
    log_path = logs_dir / f"matrix-py{version}.log"
    started = time.monotonic()

    python_cmd = resolve_python_executable(version)
    if python_cmd is None:
        detail = f"Python {version} not installed"
        log_path.parent.mkdir(parents=True, exist_ok=True)
        log_path.write_text(detail + "\n", encoding="utf-8")
        return StageResult(
            f"matrix:py{version}",
            0 if allow_missing else 1,
            time.monotonic() - started,
            str(log_path),
            f"skipped ({detail})" if allow_missing else detail,
        )

    venv_dir = output_dir / "venvs" / f"py{version.replace('.', '')}"
    outside_dir = output_dir / "outside" / f"py{version.replace('.', '')}"
    outside_dir.mkdir(parents=True, exist_ok=True)

    scripts_dir = venv_dir / ("Scripts" if sys.platform == "win32" else "bin")
    venv_python = scripts_dir / ("python.exe" if sys.platform == "win32" else "python")
    venv_xlvba = scripts_dir / ("xlvba.exe" if sys.platform == "win32" else "xlvba")

    steps: list[tuple[str, list[str], Path]] = [
        ("venv", [*python_cmd, "-m", "venv", str(venv_dir)], ROOT),
        (
            "install-wheel",
            [
                str(venv_python), "-m", "pip", "install", str(wheel),
                "--no-deps", "--no-index", "--disable-pip-version-check",
            ],
            outside_dir,
        ),
        (
            "smoke-wheel-import",
            [str(venv_python), "-I", "-c", PACKAGE_SMOKE_SNIPPET],
            outside_dir,
        ),
        ("smoke-wheel-help", [str(venv_xlvba), "help"], outside_dir),
        ("smoke-wheel-agents", [str(venv_xlvba), "agents", "install"], outside_dir),
        (
            "install-sdist",
            [
                str(venv_python), "-m", "pip", "install", str(sdist),
                "--force-reinstall", "--no-deps", "--disable-pip-version-check",
            ],
            outside_dir,
        ),
        (
            "smoke-sdist-import",
            [str(venv_python), "-I", "-c", PACKAGE_SMOKE_SNIPPET],
            outside_dir,
        ),
        ("smoke-sdist-version", [str(venv_xlvba), "version"], outside_dir),
    ]

    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("w+", encoding="utf-8", errors="replace") as handle:
        for step_name, command, cwd in steps:
            handle.write(f"--- {step_name}: {' '.join(command)} ---\n")
            handle.flush()
            completed = subprocess.run(
                command,
                cwd=cwd,
                stdout=handle,
                stderr=subprocess.STDOUT,
                timeout=240,
                check=False,
            )
            if completed.returncode != 0:
                return StageResult(
                    f"matrix:py{version}",
                    completed.returncode,
                    time.monotonic() - started,
                    str(log_path),
                    f"failed at {step_name}",
                )

    return StageResult(
        f"matrix:py{version}",
        0,
        time.monotonic() - started,
        str(log_path),
        "wheel + sdist verified",
    )


def _run_static_stage(output_dir: Path) -> list[StageResult]:
    logs_dir = output_dir / "logs"
    venv_bin = Path(sys.executable).parent
    ruff = venv_bin / ("ruff.exe" if sys.platform == "win32" else "ruff")
    mypy = venv_bin / ("mypy.exe" if sys.platform == "win32" else "mypy")

    commands: list[tuple[str, list[str]]] = [
        (
            "static:ruff",
            [str(ruff) if ruff.is_file() else "ruff", "check", "src", "tests", "scripts"],
        ),
        (
            "static:mypy",
            [str(mypy) if mypy.is_file() else "mypy", "src/xlvbatools"],
        ),
        (
            "static:fast-cov",
            [sys.executable, str(ROOT / "scripts" / "test.py"), "fast", "--coverage"],
        ),
    ]
    results: list[StageResult] = []
    for name, command in commands:
        log_path = logs_dir / f"{name.replace(':', '-')}.log"
        rc, elapsed = _run_logged(command, cwd=ROOT, log_path=log_path, timeout=300)
        results.append(StageResult(name, rc, elapsed, str(log_path)))
    return results


def _run_excel_stage(
    output_dir: Path,
    *,
    workers: int,
    profile: str,
    wheel: Path | None,
) -> StageResult:
    log_path = output_dir / "logs" / f"excel-all-{profile}.log"
    command = [
        sys.executable,
        str(ROOT / "scripts" / "test.py"),
        "excel-all",
        "--workers",
        str(workers),
        "--profile",
        profile,
        "--log-file",
        str(log_path),
    ]
    if wheel is not None:
        command.extend(("--wheel-path", str(wheel)))
    started = time.monotonic()
    with tempfile.TemporaryFile(mode="w+", encoding="utf-8", errors="replace") as sink:
        completed = subprocess.run(
            command,
            cwd=ROOT,
            stdout=sink,
            stderr=subprocess.STDOUT,
            check=False,
        )
    return StageResult(
        f"excel:{profile}",
        completed.returncode,
        time.monotonic() - started,
        str(log_path),
        f"workers={workers}",
    )


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Run parallel xlvbatools release qualification (clean build, static "
            "checks, Python wheel/sdist matrix, and parallel live Excel)."
        ),
    )
    parser.add_argument(
        "--profile",
        choices=("release", "soak"),
        default="soak",
        help="stress iteration budget for live Excel qualification (default: soak)",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=3,
        help="parallel Excel lanes for live acceptance + stress (default: 3)",
    )
    parser.add_argument(
        "--pythons",
        default="3.11,3.12,3.13,3.14,3.15",
        help="comma-separated Python minor versions for wheel/sdist verification",
    )
    parser.add_argument(
        "--allow-missing-pythons",
        action="store_true",
        help="skip Python versions that are not installed on this machine",
    )
    parser.add_argument("--skip-static", action="store_true")
    parser.add_argument("--skip-matrix", action="store_true")
    parser.add_argument("--skip-excel", action="store_true")
    parser.add_argument("--no-clean-clone", action="store_true")
    parser.add_argument("--external-workbook", action="append", default=[])
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="directory for build outputs, logs, and summary.json (default: OS temp dir)",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _parser()
    options = parser.parse_args(argv)
    if options.workers < 1:
        parser.error("--workers must be >= 1")

    overall_start = time.monotonic()
    if options.output_dir is not None:
        output_dir = options.output_dir.resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
    else:
        output_dir = Path(tempfile.mkdtemp(prefix="xlvbatools-qualify-"))

    all_results: list[StageResult] = []
    wheel: Path | None = None
    sdist: Path | None = None

    if not options.skip_matrix:
        build_result, wheel, sdist = _build_artifacts(
            output_dir, clean_clone=not options.no_clean_clone,
        )
        all_results.append(build_result)
        if not build_result.ok:
            _emit_summary(output_dir, all_results, time.monotonic() - overall_start)
            return build_result.returncode

    python_versions = [
        item.strip() for item in options.pythons.split(",") if item.strip()
    ]

    futures = []
    max_workers = 2 + (len(python_versions) if not options.skip_matrix else 0)
    with ThreadPoolExecutor(max_workers=max(1, max_workers)) as pool:
        if not options.skip_static:
            futures.append(("static", pool.submit(_run_static_stage, output_dir)))
        if not options.skip_matrix and wheel is not None and sdist is not None:
            for version in python_versions:
                futures.append((
                    f"matrix:{version}",
                    pool.submit(
                        _verify_python_version,
                        version,
                        wheel,
                        sdist,
                        output_dir,
                        allow_missing=options.allow_missing_pythons,
                    ),
                ))
        if not options.skip_excel:
            futures.append((
                "excel",
                pool.submit(
                    _run_excel_stage,
                    output_dir,
                    workers=options.workers,
                    profile=options.profile,
                    wheel=wheel,
                ),
            ))

        for future in as_completed([item[1] for item in futures]):
            outcome = future.result()
            if isinstance(outcome, list):
                all_results.extend(outcome)
            else:
                all_results.append(outcome)

    if options.external_workbook:
        ext_log = output_dir / "logs" / "external.log"
        ext_cmd = [
            sys.executable, str(ROOT / "scripts" / "test.py"), "external",
            "--log-file", str(ext_log),
        ]
        for wb in options.external_workbook:
            ext_cmd.extend(("--external-workbook", str(Path(wb).resolve())))
        started = time.monotonic()
        with tempfile.TemporaryFile(mode="w+", encoding="utf-8", errors="replace") as sink:
            completed = subprocess.run(
                ext_cmd, cwd=ROOT, stdout=sink, stderr=subprocess.STDOUT, check=False,
            )
        all_results.append(
            StageResult(
                "external", completed.returncode, time.monotonic() - started, str(ext_log),
            )
        )

    total_elapsed = time.monotonic() - overall_start
    _emit_summary(output_dir, all_results, total_elapsed)
    return 0 if all(item.ok for item in all_results) else 1


def _emit_summary(
    output_dir: Path,
    results: list[StageResult],
    total_elapsed: float,
) -> None:
    ordered = sorted(results, key=lambda item: item.name)
    payload = {
        "output_dir": str(output_dir),
        "total_wall_seconds": round(total_elapsed, 2),
        "passed": all(item.ok for item in ordered),
        "stages": [asdict(item) for item in ordered],
    }
    summary_path = output_dir / "summary.json"
    summary_path.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")

    print(f"Qualification output: {output_dir}")
    for item in ordered:
        status = "PASS" if item.ok else f"FAIL(exit={item.returncode})"
        suffix = f" [{item.detail}]" if item.detail else ""
        print(f"  {item.name:20s} {status:16s} {item.elapsed_seconds:6.1f}s{suffix}")
    print(f"Total wall time: {total_elapsed:.1f}s -> {'PASS' if payload['passed'] else 'FAIL'}")
    print(f"Summary JSON: {summary_path}", flush=True)


if __name__ == "__main__":
    os.environ.setdefault("PYTHONUNBUFFERED", "1")
    sys.exit(main())
