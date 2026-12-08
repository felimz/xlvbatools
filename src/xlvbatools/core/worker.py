"""Parent-side executor for isolated Excel operations.

The protocol deliberately uses ordinary JSON files rather than inherited
pipes.  Excel and pywin32 can retain duplicated pipe handles during teardown,
which makes an otherwise-finished parent wait indefinitely for end-of-file.
"""

from __future__ import annotations

import json
import os
import math
import subprocess
import sys
import tempfile
import time
import uuid
from typing import Any, Mapping

from xlvbatools._version import __version__
from xlvbatools.core._shutdown_diagnostics import utc_now_iso
from xlvbatools.core.process import is_process_running, kill_process_by_pid
from xlvbatools.core.protocol import WORKER_PROTOCOL_VERSION


class WorkerCreationError(RuntimeError):
    """The child interpreter could not be created; no worker PID exists."""


def _worker_python() -> tuple[str, dict[str, str] | None]:
    """Return a directly trackable interpreter preserving the active venv.

    Python's Windows venv executable can be a launcher that creates a second
    process.  Tracking that launcher defeats hard timeouts because it may exit
    while the real interpreter and Excel keep running.  Launching the base
    executable with ``__PYVENV_LAUNCHER__`` retains the venv's prefix and site
    packages without the extra process layer.
    """
    base_executable = getattr(sys, "_base_executable", None)
    if (
        os.name == "nt"
        and isinstance(base_executable, str)
        and os.path.isfile(base_executable)
        and os.path.normcase(base_executable) != os.path.normcase(sys.executable)
    ):
        environment = os.environ.copy()
        environment["__PYVENV_LAUNCHER__"] = sys.executable
        return base_executable, environment
    return sys.executable, None


def _read_json(path: str) -> dict[str, Any] | None:
    try:
        with open(path, encoding="utf-8") as handle:
            value = json.load(handle)
        return value if isinstance(value, dict) else None
    except (OSError, ValueError, TypeError):
        return None


def _terminate_owned_processes(
    process: subprocess.Popen,
    excel_pid: int | None,
    *,
    grace_period: float = 2.0,
) -> dict[str, Any]:
    """Stop the reported Excel process first, then its worker if necessary."""
    force_terminated = False
    if excel_pid is not None and is_process_running(excel_pid):
        force_terminated = kill_process_by_pid(excel_pid)

    try:
        process.wait(timeout=grace_period)
    except subprocess.TimeoutExpired:
        pass

    worker_terminated = False
    if process.poll() is None:
        process.terminate()
        worker_terminated = True
        try:
            process.wait(timeout=grace_period)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait(timeout=grace_period)

    return {
        "pid": excel_pid,
        "quit_requested": False,
        "exited_gracefully": False,
        "force_terminated": force_terminated,
        "worker_terminated": worker_terminated,
        "still_running": bool(
            excel_pid is not None and is_process_running(excel_pid)
        ),
    }


def _worker_exit_report(
    process: subprocess.Popen,
    *,
    force_terminated: bool = False,
) -> dict[str, Any]:
    """Return explicit evidence that the child interpreter was reaped."""
    reaped = False
    try:
        process.wait(timeout=0)
        reaped = True
    except subprocess.TimeoutExpired:
        pass
    still_running = process.poll() is None
    return {
        "pid": process.pid,
        "exit_code": process.returncode,
        "exited": not still_running,
        "reaped": reaped,
        "force_terminated": force_terminated,
        "still_running": still_running,
    }


def execute_worker_request(
    operation: str,
    arguments: Mapping[str, Any],
    *,
    timeout: float = 60.0,
) -> dict[str, Any]:
    """Execute exactly one attempt in a killable, spawn-clean interpreter."""
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError("timeout must be greater than zero and finite")
    if not operation or not isinstance(operation, str):
        raise ValueError("operation must be a non-empty string")
    return _execute_worker_request_once(operation, arguments, timeout=timeout)


def _execute_worker_request_once(
    operation: str,
    arguments: Mapping[str, Any],
    *,
    timeout: float,
) -> dict[str, Any]:
    request_id = str(uuid.uuid4())
    request = {
        "protocol_version": WORKER_PROTOCOL_VERSION,
        "request_id": request_id,
        "operation": operation,
        "arguments": dict(arguments),
    }
    started = time.monotonic()

    with tempfile.TemporaryDirectory(
        prefix="xlvba-worker-",
        ignore_cleanup_errors=True,
    ) as temp_dir:
        request_path = os.path.join(temp_dir, "request.json")
        result_path = os.path.join(temp_dir, "result.json")
        progress_path = os.path.join(temp_dir, "progress.json")
        log_path = os.path.join(temp_dir, "worker.log")
        with open(request_path, "w", encoding="utf-8") as handle:
            json.dump(request, handle)

        with open(log_path, "w", encoding="utf-8") as worker_log:
            worker_python, worker_environment = _worker_python()
            try:
                process = subprocess.Popen(
                    [
                        worker_python,
                        "-m",
                        "xlvbatools.core.worker_entry",
                        request_path,
                        result_path,
                        progress_path,
                    ],
                    stdin=subprocess.DEVNULL,
                    stdout=worker_log,
                    stderr=subprocess.STDOUT,
                    env=worker_environment,
                )
            except (OSError, subprocess.SubprocessError) as error:
                raise WorkerCreationError(str(error)) from error

            progress: dict[str, Any] = {
                "worker_pid": process.pid,
                "phase": "worker_start",
            }
            remaining = max(0.0, started + timeout - time.monotonic())
            try:
                process.wait(timeout=remaining)
            except subprocess.TimeoutExpired:
                pass

            if process.poll() is None:
                latest = _read_json(progress_path)
                if latest:
                    progress.update(latest)
                excel_pid = progress.get("excel_pid")
                cleanup = _terminate_owned_processes(process, excel_pid)
                # Startup may finish while the parent is waiting for worker exit.
                if excel_pid is None:
                    final_progress = _read_json(progress_path)
                    if final_progress and final_progress.get("excel_pid"):
                        progress.update(final_progress)
                        excel_pid = progress["excel_pid"]
                        late_cleanup = _terminate_owned_processes(process, excel_pid)
                        late_cleanup["worker_terminated"] = cleanup["worker_terminated"]
                        cleanup = late_cleanup
                worker_exit = _worker_exit_report(
                    process,
                    force_terminated=bool(cleanup.get("worker_terminated")),
                )
                return {
                    "protocol_version": WORKER_PROTOCOL_VERSION,
                    "request_id": request_id,
                    "operation": operation,
                    "success": False,
                    "phase": progress.get("phase", "timeout"),
                    "timed_out": True,
                    "timeout_seconds": timeout,
                    "elapsed_seconds": time.monotonic() - started,
                    "worker_pid": process.pid,
                    "executor_pid": process.pid,
                    "excel_pid": excel_pid,
                    "primary_error": (
                        f"{operation} exceeded {timeout:.3f} seconds"
                    ),
                    "dialog_events": [],
                    "cleanup": cleanup,
                    "worker_exit": worker_exit,
                    "progress": dict(progress),
                }

            # Make process ownership explicit before examining the worker's
            # result. This is distinct from Excel's CleanupReport.
            process.wait()

        result = _read_json(result_path)
        if result is None:
            # A worker can publish ownership and exit between polling intervals.
            # Read its final durable phase before deciding whether replay is safe.
            latest = _read_json(progress_path)
            if latest:
                progress.update(latest)
            output = ""
            try:
                with open(log_path, encoding="utf-8", errors="replace") as handle:
                    output = handle.read()[-4000:]
            except OSError:
                pass
            cleanup = _terminate_owned_processes(
                process, progress.get("excel_pid"), grace_period=0.5,
            )
            phase = progress.get("phase", "worker_exit")
            if latest is None and os.path.exists(progress_path):
                phase = "worker_exit"  # Last ownership transition could not be read.
            primary_error = (
                f"Worker exited without a result (exit code {process.returncode})"
            )
            response = {
                "protocol_version": WORKER_PROTOCOL_VERSION,
                "request_id": request_id,
                "operation": operation,
                "success": False,
                "phase": phase,
                "elapsed_seconds": time.monotonic() - started,
                "worker_pid": process.pid,
                "executor_pid": process.pid,
                "excel_pid": progress.get("excel_pid"),
                "primary_error": primary_error,
                "worker_output": output,
                "dialog_events": [],
                "cleanup": cleanup,
                "worker_exit": _worker_exit_report(
                    process,
                    force_terminated=bool(cleanup.get("worker_terminated")),
                ),
                "progress": dict(progress),
            }
            if phase == "worker_start" and progress.get("excel_pid") is None:
                response["error"] = {
                    "code": "worker_start_failed",
                    "message": primary_error,
                }
            return response

        result.setdefault("protocol_version", WORKER_PROTOCOL_VERSION)
        result.setdefault("request_id", request_id)
        result.setdefault("operation", operation)
        result.setdefault("worker_pid", process.pid)
        result["executor_pid"] = process.pid
        result.setdefault("elapsed_seconds", time.monotonic() - started)
        result["worker_exit"] = _worker_exit_report(process)
        cleanup_map = result.get("cleanup")
        if isinstance(cleanup_map, dict):
            cleanup_details = cleanup_map.get("details")
            if isinstance(cleanup_details, dict):
                cleanup_details.setdefault("xlvbatools_version", __version__)
                shutdown_diag = cleanup_details.get("shutdown_diagnostics")
                if isinstance(shutdown_diag, dict):
                    shutdown_diag.setdefault("request_id", request_id)
                    shutdown_diag.setdefault("worker_pid", process.pid)
                    shutdown_diag["worker_exit_utc"] = utc_now_iso()
        if not result.get("success") and "worker_output" not in result:
            try:
                with open(log_path, encoding="utf-8", errors="replace") as handle:
                    output = handle.read()[-4000:]
                if output:
                    result["worker_output"] = output
            except OSError:
                pass
        return result
