"""
Configuration Loader
=====================
Reads xlvbatools.toml from the project directory, merges with defaults,
and returns a validated XlvbaConfig.

Search strategy: walk up from CWD (or a given starting directory) until
xlvbatools.toml is found, or return defaults.
"""

import logging
import os
import tomllib

from xlvbatools.config.schema import (
    XlvbaConfig, SnapshotConfig, BackupConfig, LintConfig,
)

from xlvbatools.errors import ConfigurationError

logger = logging.getLogger(__name__)

CONFIG_FILENAME = "xlvbatools.toml"


def load_config(start_dir: str | None = None) -> XlvbaConfig:
    """
    Load configuration from xlvbatools.toml, walking up from start_dir.

    If no config file is found, returns defaults.

    Parameters
    ----------
    start_dir : str, optional
        Starting directory (default: CWD).

    Returns
    -------
    XlvbaConfig
        Parsed and validated configuration.
    """
    config_path = find_config(start_dir)

    if config_path is None:
        logger.debug("No xlvbatools.toml found, using defaults")
        return XlvbaConfig(config_dir=os.path.abspath(start_dir or os.getcwd()))

    logger.info(f"Loading config from: {config_path}")
    return _parse_toml(config_path)


def find_config(start_dir: str | None = None) -> str | None:
    """
    Walk up from start_dir looking for xlvbatools.toml.

    Returns the absolute path to the config file, or None.
    """
    current = os.path.abspath(start_dir or os.getcwd())

    while True:
        candidate = os.path.join(current, CONFIG_FILENAME)
        if os.path.isfile(candidate):
            return candidate

        parent = os.path.dirname(current)
        if parent == current:
            break
        current = parent

    return None


_ALLOWED_ROOT_KEYS = frozenset({"xlvbatools"})
_ALLOWED_SECTION_KEYS = frozenset({
    "workbook", "vba_source", "snapshots_dir", "log_dir", "log_name",
    "snapshots", "backups", "lint",
})
_ALLOWED_SNAPSHOT_KEYS = frozenset({"rolling_limit"})
_ALLOWED_BACKUP_KEYS = frozenset({"limit"})
_ALLOWED_LINT_KEYS = frozenset({"protected_sheets", "disabled_rules"})


def _reject_unknown_keys(
    table_data: dict,
    allowed: frozenset[str],
    *,
    section_name: str,
    config_path: str,
) -> None:
    unknown = sorted(set(table_data) - allowed)
    if unknown:
        raise ConfigurationError(
            f"Unknown configuration key(s) in {section_name} of {config_path}: "
            + ", ".join(unknown)
        )


def _parse_toml(config_path: str) -> XlvbaConfig:
    """Parse a TOML file into an XlvbaConfig."""
    try:
        with open(config_path, "rb") as f:
            data = tomllib.load(f)
    except tomllib.TOMLDecodeError as error:
        raise ConfigurationError(f"Invalid TOML in {config_path}: {error}") from error
    except OSError as error:
        raise ConfigurationError(f"Could not read configuration file {config_path}: {error}") from error

    _reject_unknown_keys(data, _ALLOWED_ROOT_KEYS, section_name="root", config_path=config_path)

    def table(parent, key):
        value = parent.get(key, {})
        if not isinstance(value, dict):
            raise ConfigurationError(f"{key} must be a TOML table in {config_path}")
        return value

    section = table(data, "xlvbatools")
    _reject_unknown_keys(section, _ALLOWED_SECTION_KEYS, section_name="[xlvbatools]", config_path=config_path)

    # Build nested configs
    snap_data = table(section, "snapshots")
    _reject_unknown_keys(snap_data, _ALLOWED_SNAPSHOT_KEYS, section_name="[xlvbatools.snapshots]", config_path=config_path)
    backup_data = table(section, "backups")
    _reject_unknown_keys(backup_data, _ALLOWED_BACKUP_KEYS, section_name="[xlvbatools.backups]", config_path=config_path)
    lint_data = table(section, "lint")
    _reject_unknown_keys(lint_data, _ALLOWED_LINT_KEYS, section_name="[xlvbatools.lint]", config_path=config_path)

    cfg = XlvbaConfig(
        workbook=section.get("workbook", "workbook.xlsm"),
        vba_source=section.get("vba_source", "vba_source"),
        snapshots_dir=section.get("snapshots_dir", "snapshots"),
        log_dir=section.get("log_dir", "logs"),
        log_name=section.get("log_name", "xlvbatools"),
        snapshots=SnapshotConfig(
            rolling_limit=snap_data.get("rolling_limit", 10),
        ),
        backups=BackupConfig(
            limit=backup_data.get("limit", 5),
        ),
        lint=LintConfig(
            protected_sheets=lint_data.get("protected_sheets", []),
            disabled_rules=lint_data.get("disabled_rules", []),
        ),
        config_dir=os.path.dirname(os.path.abspath(config_path)),
    )

    errors = cfg.validate()
    if errors:
        raise ConfigurationError(f"Invalid configuration in {config_path}: " + "; ".join(errors))

    return cfg
