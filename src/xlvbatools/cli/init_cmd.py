"""
xlvba init -- Project scaffolding command
==========================================
Creates an xlvbatools.toml configuration file and optional directory structure
in the current working directory.
"""

import importlib.resources
import json
import os
import re
import tempfile
from dataclasses import dataclass
from pathlib import Path

from xlvbatools.config.schema import XlvbaConfig
from xlvbatools.errors import ConfigurationError


TEMPLATE_TOML = '''[xlvbatools]
workbook = {workbook_toml}
vba_source = "vba_source"
snapshots_dir = "snapshots"
log_dir = "logs"
log_name = "xlvbatools"

[xlvbatools.snapshots]
rolling_limit = 10

[xlvbatools.backups]
limit = 5

[xlvbatools.lint]
protected_sheets = []
disabled_rules = []
'''


@dataclass(frozen=True)
class InitOutput:
    """Structured result of project initialization."""

    config_path: str
    workbook: str
    directories: tuple[str, ...]
    agents_status: str
    used_default_workbook: bool


@dataclass(frozen=True)
class AgentTemplateInstallOutput:
    """Files affected by a non-destructive agent-template installation."""

    destination: str
    installed: tuple[str, ...]
    skipped: tuple[str, ...]
    overwritten: tuple[str, ...]

    @property
    def status(self) -> str:
        if self.overwritten:
            return "updated"
        if self.installed:
            return "installed"
        return "skipped_existing"


def run_init(args) -> InitOutput:
    """Initialize a project without writing presentation text to stdout."""
    config_path = os.path.join(os.getcwd(), "xlvbatools.toml")

    if os.path.exists(config_path) and not getattr(args, "force", False):
        raise FileExistsError(
            f"xlvbatools.toml already exists at {config_path}; use --force to overwrite"
        )

    # Determine and validate workbook path
    detected = None if args.workbook else _find_workbook()
    workbook = args.workbook or detected or "workbook.xlsm"
    candidate_cfg = XlvbaConfig(workbook=workbook, config_dir=os.getcwd())
    errors = candidate_cfg.validate()
    if errors:
        raise ConfigurationError("; ".join(errors))

    # Write config file atomically with safe TOML basic-string escaping
    normalized_workbook = (
        workbook if workbook.startswith("\\\\") else workbook.replace("\\", "/")
    )
    content = TEMPLATE_TOML.format(workbook_toml=json.dumps(normalized_workbook))
    fd, temp_path = tempfile.mkstemp(prefix=".xlvbatools.toml.", dir=os.getcwd())
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        os.replace(temp_path, config_path)
    except BaseException:
        try:
            os.unlink(temp_path)
        except OSError:
            pass
        raise

    # Create standard directories
    directories = (
        "vba_source/modules",
        "vba_source/classes",
        "vba_source/sheets",
        "snapshots",
        "logs",
    )
    for dirname in directories:
        path = os.path.join(os.getcwd(), dirname)
        os.makedirs(path, exist_ok=True)

    # Optionally install .agents/ template
    agents_status = "not_requested"
    if args.agents:
        agents_status = install_agents_template().status

    return InitOutput(
        config_path=os.path.abspath(config_path),
        workbook=workbook,
        directories=tuple(os.path.abspath(path) for path in directories),
        agents_status=agents_status,
        used_default_workbook=args.workbook is None and detected is None,
    )


def _find_workbook() -> str | None:
    """Look for a .xlsm file in the current directory."""
    for path in sorted(Path.cwd().iterdir()):
        if path.suffix.casefold() == ".xlsm" and not path.name.startswith("~$") and path.is_file():
            return path.name
    return None


READ_ORDER = (".agents/AGENTS.md", ".agents/skills/xlvba-toolchain/SKILL.md")
_PROCEDURES = {
    "setup": ".agents/skills/get-started/SKILL.md",
    "source_review": ".agents/skills/source-review/SKILL.md",
    "vba_sync": ".agents/skills/vba-edit/SKILL.md",
    "inspection_and_edits": ".agents/skills/workbook/SKILL.md",
    "macro_and_workflow": ".agents/skills/excel-workflow/SKILL.md",
    "diagnosis": ".agents/skills/vba-debug/SKILL.md",
}
# Preserve both sets of public JSON keys while maintaining one route per task.
TASK_GUIDES = {
    **_PROCEDURES,
    **{f"{task}_skill": path for task, path in _PROCEDURES.items()},
    "python": ".agents/skills/xlvba-toolchain/references/python-rules.md",
    "vba": ".agents/skills/xlvba-toolchain/references/vba-rules.md",
}

def _agent_bundle() -> dict[str, bytes]:
    """Install only declared routes, even if a build directory contains old templates."""
    root = importlib.resources.files("xlvbatools").joinpath("templates/agents")
    files = {}
    for route in sorted(set(READ_ORDER) | set(TASK_GUIDES.values())):
        relative = route.removeprefix(".agents/")
        if relative != "AGENTS.md" and not relative.startswith("skills/"):
            raise ValueError(f"Unsupported agent template path: {route}")
        content = root.joinpath(*relative.split("/")).read_bytes()
        if re.search(r"(?i)(?:^|[/(`\\])(?:rules|workflows)[/\\]", content.decode("utf-8")):
            raise ValueError(f"Legacy guidance reference in {route}")
        files[relative] = content
    return files


def _check_agent_target(path: Path) -> None:
    parts = [part.casefold() for part in path.parts]
    for parent, child in zip(parts, parts[1:]):
        if parent in {".agents", ".agent"} and child in {"rules", "workflows"}:
            raise ValueError(f"Refusing legacy guidance destination: {path}")


def install_agents_template(
    destination: str | os.PathLike[str] = ".agents",
    *,
    force: bool = False,
) -> AgentTemplateInstallOutput:
    """Copy packaged guidance without deleting project-specific agent files."""
    destination_path = Path(destination).resolve()
    installed: list[str] = []
    skipped: list[str] = []
    overwritten: list[str] = []
    try:
        # Validate the entire bundle and destination before replacing any file.
        bundle = _agent_bundle()
        for relative in bundle:
            target = destination_path / relative
            resolved = target.resolve()
            _check_agent_target(resolved)
            if resolved != target:
                raise ValueError(f"Redirected agent template path: {target}")

        for relative, content in bundle.items():
            dest_path = destination_path / relative
            existed = dest_path.exists()
            if existed and not force:
                skipped.append(relative)
                continue
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            dest_path.write_bytes(content)
            (overwritten if existed else installed).append(relative)
        return AgentTemplateInstallOutput(
            destination=str(destination_path),
            installed=tuple(sorted(installed)),
            skipped=tuple(sorted(skipped)),
            overwritten=tuple(sorted(overwritten)),
        )
    except Exception as e:
        raise RuntimeError(f"Could not install .agents/ templates: {e}") from e
