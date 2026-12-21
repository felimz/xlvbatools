"""Installed-wheel contract test in a clean consumer environment."""

import json
import os
from pathlib import Path
import subprocess
import sys
import zipfile

import pytest


@pytest.mark.distribution
def test_built_wheel_exposes_public_wrapper_api(request, tmp_path):
    from xlvbatools import __version__

    project_root = Path(__file__).resolve().parents[1]
    wheel_dir = tmp_path / "wheel"
    venv_dir = tmp_path / "consumer-venv"
    outside = tmp_path / "outside"
    wheel_dir.mkdir()
    outside.mkdir()

    prebuilt = request.config.getoption("--wheel-path") or os.environ.get("XLVBA_WHEEL_PATH")
    if prebuilt and Path(prebuilt).is_file():
        wheel = Path(prebuilt).resolve()
    else:
        built = subprocess.run(
            [
                sys.executable, "-m", "pip", "wheel", str(project_root),
                "--no-deps", "--wheel-dir", str(wheel_dir),
            ],
            capture_output=True,
            text=True,
            timeout=120,
        )
        assert built.returncode == 0, built.stdout + built.stderr
        wheel = next(wheel_dir.glob("xlvbatools-*.whl"))
    assert wheel.name.startswith(f"xlvbatools-{__version__}-")

    created = subprocess.run(
        [sys.executable, "-m", "venv", str(venv_dir)],
        capture_output=True,
        text=True,
        timeout=120,
    )
    assert created.returncode == 0, created.stdout + created.stderr
    consumer_python = venv_dir / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")

    installed = subprocess.run(
        [
            str(consumer_python), "-m", "pip", "install", str(wheel),
            "--no-deps",
            "--no-index",
            "--disable-pip-version-check",
        ],
        capture_output=True,
        text=True,
        timeout=120,
    )
    assert installed.returncode == 0, installed.stdout + installed.stderr

    code = (
        "import importlib.resources, json, pathlib, sys; "
        "import xlvbatools; "
        "from xlvbatools import (GridlineOptions, MacroStep, Operation, OperationRequest, OperationResult, "
        "Project, VBAIssue, WORKFLOW_SCHEMA_VERSION, WorkflowOutput); "
        "from xlvbatools.core.protocol import WORKER_PROTOCOL_VERSION; "
        "print(json.dumps({'module': xlvbatools.__file__, 'version': xlvbatools.__version__, "
        "'exports': [item.__name__ for item in "
        "(Project, Operation, OperationRequest, OperationResult, VBAIssue, MacroStep, "
        "WorkflowOutput, GridlineOptions)], "
        "'gridlines': GridlineOptions(mode='custom', opacity=0.25).to_dict(), "
        "'worker_protocol': WORKER_PROTOCOL_VERSION, "
        "'workflow_schema': WORKFLOW_SCHEMA_VERSION, "
        "'agent_template': importlib.resources.files('xlvbatools')"
        ".joinpath('templates/agents/AGENTS.md').is_file()}))"
    )
    imported = subprocess.run(
        [str(consumer_python), "-I", "-c", code],
        cwd=outside,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert imported.returncode == 0, imported.stdout + imported.stderr
    payload = json.loads(imported.stdout)
    assert Path(payload["module"]).resolve().is_relative_to(venv_dir.resolve())
    assert payload["version"] == __version__
    assert payload["exports"] == [
        "Project", "Operation", "OperationRequest", "OperationResult", "VBAIssue",
        "MacroStep", "WorkflowOutput", "GridlineOptions",
    ]
    assert payload["gridlines"]["mode"] == "custom"
    assert payload["gridlines"]["opacity"] == 0.25
    assert payload["worker_protocol"] == "2.2"
    assert payload["workflow_schema"] == "1.0"
    assert payload["agent_template"] is True

    consumer_xlvba = venv_dir / ("Scripts/xlvba.exe" if sys.platform == "win32" else "bin/xlvba")
    discovered = subprocess.run(
        [str(consumer_xlvba), "help"],
        cwd=outside,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert discovered.returncode == 0, discovered.stdout + discovered.stderr
    discovery = json.loads(discovered.stdout)
    assert discovery["operation"] == "help"
    assert discovery["data"]["agent_templates"]["destination"] == ".agents/"
    workflow_command = next(
        item for item in discovery["data"]["commands"] if item["name"] == "workflow"
    )
    assert workflow_command["input_schema"]["workflow_schema_version"] == "1.0"

    existing = set(outside.iterdir())
    agent_install = subprocess.run(
        [str(consumer_xlvba), "agents", "install"],
        cwd=outside,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert agent_install.returncode == 0, agent_install.stdout + agent_install.stderr
    install_payload = json.loads(agent_install.stdout)
    assert install_payload["operation"] == "agents_install"
    templates = project_root / "src/xlvbatools/templates/agents"
    expected = {
        path.relative_to(templates).as_posix(): path.read_bytes()
        for path in templates.rglob("*.md")
    }
    with zipfile.ZipFile(wheel) as archive:
        prefix = "xlvbatools/templates/agents/"
        shipped = {name.removeprefix(prefix) for name in archive.namelist()
                   if name.startswith(prefix) and not name.endswith("/")}
    assert shipped == set(expected)
    assert all(name == "AGENTS.md" or name.startswith("skills/") for name in shipped)
    assert install_payload["data"]["installed"] == sorted(expected)
    for relative, contents in expected.items():
        assert (outside / ".agents" / relative).read_bytes() == contents, relative
    assert set(outside.iterdir()) == existing | {outside / ".agents"}

    guidance = subprocess.run(
        [str(consumer_xlvba), "agents"], cwd=outside, check=True,
        capture_output=True, text=True, timeout=30,
    )
    routes = json.loads(guidance.stdout)["data"]
    tasks = routes["task_guides"]
    for key in ("setup", "source_review", "vba_sync", "inspection_and_edits",
                "macro_and_workflow", "diagnosis"):
        assert tasks[key] == tasks[key + "_skill"]
        assert tasks[key].endswith("/SKILL.md")
        assert (outside / tasks[key]).is_file()
    assert set(routes["read_order"] + list(routes["task_guides"].values())) == {
        f".agents/{relative}" for relative in expected
    }
