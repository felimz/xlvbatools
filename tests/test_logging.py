"""
Tests for xlvbatools.logging -- Centralized logging configuration.
"""

import os
import pytest


@pytest.mark.unit
class TestLogging:
    """Test logging setup."""

    def test_setup_logging_creates_file(self, tmp_path):
        from xlvbatools.logging import setup_logging
        log_file = setup_logging(
            verbose=False,
            tool_name="test",
            log_dir=str(tmp_path),
            log_name="test_log",
        )
        assert os.path.exists(log_file)
        assert "test_log.log" in log_file

    def test_setup_logging_verbose(self, tmp_path):
        import logging
        from xlvbatools.logging import setup_logging
        setup_logging(
            verbose=True,
            tool_name="test_verbose",
            log_dir=str(tmp_path),
        )
        root = logging.getLogger("xlvbatools")
        # Console handler should be at DEBUG level when verbose
        console_handlers = [h for h in root.handlers
                           if isinstance(h, logging.StreamHandler)
                           and not isinstance(h, logging.FileHandler)]
        assert any(h.level == logging.DEBUG for h in console_handlers)

    def test_get_latest_log_returns_none_for_missing(self, tmp_path):
        from xlvbatools.logging import get_latest_log
        result = get_latest_log(str(tmp_path))
        assert result is None

    def test_get_latest_log_returns_path_after_setup(self, tmp_path):
        from xlvbatools.logging import setup_logging, get_latest_log
        setup_logging(log_dir=str(tmp_path))
        result = get_latest_log(str(tmp_path))
        assert result is not None
        assert os.path.exists(result)


@pytest.mark.unit
def test_reconfiguration_preserves_host_logging_and_closes_previous_log(tmp_path):
    import logging
    from xlvbatools.logging import setup_logging

    root = logging.getLogger()
    host_handlers, host_level = tuple(root.handlers), root.level
    setup_logging(log_dir=str(tmp_path), log_name="first")
    package = logging.getLogger("xlvbatools")
    previous = next(h for h in package.handlers if isinstance(h, logging.FileHandler))
    setup_logging(log_dir=str(tmp_path), log_name="second")
    assert previous.stream is None
    assert previous not in package.handlers
    assert (tuple(root.handlers), root.level) == (host_handlers, host_level)
