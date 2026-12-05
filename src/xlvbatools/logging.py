"""
Centralized Logging for xlvbatools
====================================
Configures console and rotating file handlers for all CLI and library operations.

Usage in CLI tools:
    from xlvbatools.logging import setup_logging
    log_file = setup_logging(verbose=args.verbose, tool_name="extract")

Usage in library code (no changes needed):
    import logging
    logger = logging.getLogger(__name__)
    logger.info("This goes to both console and file")
"""

import logging
from logging.handlers import RotatingFileHandler
import os
import sys
from threading import Lock


_setup_lock = Lock()
_owned_handlers: list[logging.Handler] = []

# Formats
CONSOLE_FORMAT = "%(levelname)s: %(message)s"
FILE_FORMAT = "%(asctime)s %(levelname)-8s [%(name)s] %(message)s"
FILE_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"


class PathNormalizingFormatter(logging.Formatter):
    """Custom log formatter that normalizes all Windows backslashes in logs to forward slashes."""
    def format(self, record: logging.LogRecord) -> str:
        formatted = super().format(record)
        return formatted.replace("\\", "/")


def setup_logging(
    verbose: bool = False,
    tool_name: str = "xlvbatools",
    log_dir: str | None = None,
    log_name: str = "xlvbatools",
) -> str:
    """
    Configure logging for the current session.

    Parameters
    ----------
    verbose : bool
        If True, console shows DEBUG. Otherwise INFO.
    tool_name : str
        Name of the CLI tool or operation (logged at session start).
    log_dir : str, optional
        Directory for log files. Defaults to ``logs/`` in CWD.
    log_name : str
        Base name for the log file (default: ``xlvbatools``).

    Returns
    -------
    str
        Absolute path to the log file.
    """
    if not log_name or "/" in log_name or "\\" in log_name or log_name in {".", ".."}:
        raise ValueError(f"Invalid log_name: {log_name!r}")
    if log_dir is None:
        log_dir = os.path.join(os.getcwd(), "logs")
    os.makedirs(log_dir, exist_ok=True)

    log_filepath = os.path.abspath(os.path.join(log_dir, f"{log_name}.log")).replace("\\", "/")

    # Console handler (stderr)
    console_handler = logging.StreamHandler(sys.stderr)
    console_handler.setLevel(logging.DEBUG if verbose else logging.INFO)
    console_handler.setFormatter(PathNormalizingFormatter(CONSOLE_FORMAT))

    package_logger = logging.getLogger("xlvbatools")
    with _setup_lock:
        for handler in _owned_handlers:
            package_logger.removeHandler(handler)
            handler.close()
        _owned_handlers.clear()

        # Rotating File handler (always DEBUG, max 1MB, 3 backups)
        file_handler = RotatingFileHandler(
            log_filepath, maxBytes=1024 * 1024, backupCount=3, encoding="utf-8"
        )
        file_handler.setLevel(logging.DEBUG)
        file_handler.setFormatter(
            PathNormalizingFormatter(FILE_FORMAT, datefmt=FILE_DATE_FORMAT)
        )
        _owned_handlers[:] = [console_handler, file_handler]
        for handler in _owned_handlers:
            package_logger.addHandler(handler)
        package_logger.setLevel(logging.DEBUG)
        package_logger.propagate = False

    # Log the session start
    logger = package_logger.getChild(tool_name)
    logger.debug(f"Session started: {tool_name}")
    logger.debug(f"Log file: {log_filepath}")
    logger.debug(f"Python: {sys.version}")
    cwd_path = os.getcwd().replace("\\", "/")
    logger.debug(f"CWD: {cwd_path}")

    return log_filepath


def get_latest_log(log_dir: str | None = None, log_name: str = "xlvbatools") -> str | None:
    """Return the path to the main log file, or None."""
    if not log_name or "/" in log_name or "\\" in log_name or log_name in {".", ".."}:
        raise ValueError(f"Invalid log_name: {log_name!r}")
    if log_dir is None:
        log_dir = os.path.join(os.getcwd(), "logs")
    log_file = os.path.abspath(os.path.join(log_dir, f"{log_name}.log")).replace("\\", "/")
    return log_file if os.path.exists(log_file) else None
