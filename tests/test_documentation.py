"""Contract tests for documentation and generated agent guidance."""

import json
from pathlib import Path
import re
import shlex

import pytest


ROOT = Path(__file__).resolve().parents[1]


def _documentation_files() -> tuple[Path, ...]:
    top_level = (ROOT / "README.md", ROOT / "CONTRIBUTING.md", ROOT / "AGENTS.md")
    trees = (
        ROOT / "docs",
        ROOT / ".agents",
        ROOT / "src/xlvbatools/templates/agents",
    )
    return top_level + tuple(
        path
        for tree in trees
        for path in tree.rglob("*.md")
    )


@pytest.mark.unit
def test_active_agent_guidance_matches_packaged_templates():
    active_root = ROOT / ".agents"
    packaged_root = ROOT / "src/xlvbatools/templates/agents"
    active_files = {
        path.relative_to(active_root)
        for path in active_root.rglob("*")
        if path.is_file() and "__pycache__" not in path.parts
    }
    packaged_files = {
        path.relative_to(packaged_root)
        for path in packaged_root.rglob("*")
        if path.is_file() and "__pycache__" not in path.parts
    }
    assert active_files == packaged_files
    for relative in active_files:
        active = (ROOT / ".agents" / relative).read_bytes()
        packaged = (packaged_root / relative).read_bytes()
        assert active == packaged, relative
    assert not (ROOT / "templates/agents").exists()


@pytest.mark.unit
def test_root_guide_reaches_the_complete_skill_bundle():
    guide = (ROOT / "AGENTS.md").read_text(encoding="utf-8")
    routes = set(re.findall(r"\]\(([^)]+)\)", guide))
    assert {".agents/AGENTS.md", ".agents/skills/xlvba-toolchain/SKILL.md"} <= routes

    bundle = ROOT / ".agents"
    skill = bundle / "skills/xlvba-toolchain/SKILL.md"
    links = re.findall(r"\]\(([^)]+)\)", skill.read_text(encoding="utf-8"))
    assert {(skill.parent / link).resolve() for link in links} == {
        bundle / "AGENTS.md",
        *(bundle / "skills/xlvba-toolchain/references").glob("*.md"),
        *(p for p in bundle.glob("skills/*/SKILL.md") if p != skill),
    }


@pytest.mark.unit
def test_agent_command_examples_parse_and_bound_excel_execution():
    from xlvbatools.cli.parser import build_parser

    parser = build_parser()
    commands = set()
    for guide in (ROOT / ".agents/skills").glob("*/SKILL.md"):
        text = guide.read_text(encoding="utf-8")
        for block in re.findall(r"```powershell\n(.*?)```", text, re.DOTALL):
            for line in block.splitlines():
                if not line.startswith("xlvba "):
                    continue
                argv = shlex.split(line)[1:]
                args = parser.parse_args(argv)
                commands.add(args.command)
                if hasattr(args, "timeout") and not (
                    args.command == "lint" and args.source and not args.workbook
                ):
                    assert "--timeout" in argv and args.timeout > 0, line
                if args.command in {"run", "workflow"}:
                    assert "--no-save" in argv and not args.save, line
    assert {"lint", "dump", "modify", "run", "workflow"} <= commands


@pytest.mark.unit
def test_agent_workflow_request_validates_and_reads_back_in_the_same_session():
    from xlvbatools import WORKFLOW_SCHEMA_VERSION, InspectStep, MacroStep, ModifyStep
    from xlvbatools.workflow import _steps_from_payload

    guide = (ROOT / ".agents/skills/excel-workflow/SKILL.md").read_text(encoding="utf-8")
    request = json.loads(guide.split("```json\n", 1)[1].split("```", 1)[0])
    assert request["workflow_schema_version"] == WORKFLOW_SCHEMA_VERSION
    inputs, calculate, results = _steps_from_payload(request["steps"])
    assert isinstance(inputs, ModifyStep)
    assert isinstance(calculate, MacroStep)
    assert isinstance(results, InspectStep)
    assert results.include_data and results.cell_range and not results.include_screenshots


@pytest.mark.unit
def test_readme_indexes_every_document():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    missing = [
        path.name
        for path in (ROOT / "docs").glob("*.md")
        if f"docs/{path.name}" not in readme
    ]
    assert not missing, missing


@pytest.mark.unit
def test_api_reference_names_every_public_export():
    import xlvbatools

    reference = (ROOT / "docs/api-reference.md").read_text(encoding="utf-8")
    missing = [name for name in xlvbatools.__all__ if f"`{name}`" not in reference]
    assert not missing, missing


@pytest.mark.unit
def test_documented_local_markdown_links_resolve():
    link_pattern = re.compile(r"\[[^\]]+\]\(([^)]+)\)")
    failures: list[str] = []
    for document in _documentation_files():
        for target in link_pattern.findall(document.read_text(encoding="utf-8")):
            if target.startswith(("http://", "https://", "mailto:", "#")):
                continue
            path_text = target.split("#", 1)[0]
            if path_text and not (document.parent / path_text).exists():
                failures.append(f"{document.relative_to(ROOT)} -> {target}")
    assert not failures, failures


@pytest.mark.unit
def test_application_guidance_uses_only_the_v1_public_boundary():
    combined = "\n".join(
        path.read_text(encoding="utf-8") for path in _documentation_files()
    )
    stale_patterns = (
        r"\bXlvbaProject\b",
        r"\bfrom_legacy\b",
        r"\bsnapshot_manager\b",
        r"from xlvbatools\.(?:core|analysis|macro|snapshot|vba|workbook)\b",
        r"\bUse ExcelSession\b",
        r"\bKill stale Excel\b",
    )
    for pattern in stale_patterns:
        assert re.search(pattern, combined) is None, pattern
    assert "xlvbatools.Project" in combined
    assert "require_clean_shutdown()" in combined


@pytest.mark.unit
def test_documentation_describes_machine_first_cli_output():
    combined = "\n".join(
        path.read_text(encoding="utf-8") for path in _documentation_files()
    )
    assert "machine-first" in combined
    assert "JSON envelope by default" in combined
    assert "--output-format text" in combined
    assert "--output-format table" in combined
    assert " --json" not in combined


@pytest.mark.unit
def test_get_started_covers_supported_invocation_contract():
    guide = (ROOT / "docs/get-started.md").read_text(encoding="utf-8")

    required_snippets = (
        r".\.venv\Scripts\xlvba.exe",
        "xlvba help",
        "--workbook",
        "--source",
        "--timeout",
        "--dry-run",
        "--include-hidden-sheets",
        "--named-range",
        "--no-save",
        "--visible",
        "workflow --file",
        "Project.workflow(",
        "MacroStep",
        "ModifyStep",
        "InspectStep",
        "--text",
        "--table",
        "ConvertFrom-Json",
        "from xlvbatools import Project",
        "Project.from_config()",
        "Project.open(",
        "require_success()",
        "require_clean_shutdown()",
    )
    missing = [snippet for snippet in required_snippets if snippet not in guide]
    assert not missing, missing

    workflow = (ROOT / ".agents/skills/get-started/SKILL.md").read_text(
        encoding="utf-8"
    )
    assert "from xlvbatools import Project" in workflow
    assert "--dry-run --timeout" in workflow
    assert "--named-range" in workflow
    assert "--no-save" in workflow
    assert "Default stdout is one JSON result envelope" in workflow
    assert "Not currently exposed by `xlvba run`" not in guide
    assert "excel-workflow/SKILL.md" in workflow

    workflow_guide = (ROOT / "docs/workflows.md").read_text(encoding="utf-8")
    assert '"workflow_schema_version": "1.0"' in workflow_guide
    assert "one overall timeout" in workflow_guide
    assert "does not provide database rollback" in workflow_guide


@pytest.mark.unit
def test_agent_installation_and_discovery_are_documented():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    guide = (ROOT / "docs/agent-integration.md").read_text(encoding="utf-8")
    agents = (ROOT / ".agents/AGENTS.md").read_text(encoding="utf-8")
    combined = "\n".join((readme, guide, agents))

    assert "xlvba help" in combined
    assert "xlvba COMMAND --help" in combined
    assert "xlvba agents install" in combined
    assert "xlvba init --agents" in combined
    assert ".agents/` (plural)" in combined
    assert "project-specific extra files" in combined
    assert "does not install the Python package" in combined
    assert "does not" in combined and "xlvbatools.toml" in combined


@pytest.mark.unit
def test_vba_agent_rule_explicitly_forbids_global_excel_termination():
    rules = (ROOT / ".agents/skills/xlvba-toolchain/references/vba-rules.md").read_text(encoding="utf-8")
    assert "Never run `taskkill /im EXCEL.EXE`" in rules
    assert "Only an operation-owned PID" in (
        ROOT / ".agents/skills/xlvba-toolchain/references/python-rules.md"
    ).read_text(encoding="utf-8")


@pytest.mark.unit
def test_testing_contract_is_tiered_and_consumer_independent():
    guide = (ROOT / "docs/testing.md").read_text(encoding="utf-8")
    for marker in ("unit", "integration", "excel", "distribution", "external"):
        assert f"`{marker}`" in guide
    assert "scripts/test.py excel-smoke" in guide
    assert "scripts/test.py stress" in guide
    assert "--external-workbook" in guide
    assert "never scans" in guide

    assert not (ROOT / "tests/test_integration_samples.py").exists()
    external_source = (ROOT / "tests/test_external_workbook.py").read_text(
        encoding="utf-8"
    )
    request_source = external_source.split("def _requested_workbooks", 1)[1].split(
        "\ndef ", 1
    )[0]
    for discovery_api in (".glob(", ".rglob(", "os.walk("):
        assert discovery_api not in request_source
    for consumer_reference in (
        "sample_" + "workbooks",
        "Antigravity" + "Projects",
        "wa_" + "ocean",
    ):
        assert consumer_reference not in external_source
