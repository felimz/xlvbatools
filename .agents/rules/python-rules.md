---
trigger: glob
globs: "**/*.py, pyproject.toml"
description: Build and test Python wrappers for xlvbatools using the public API and independent Excel and worker evidence.
---

# Python wrappers

Import names exported by `xlvbatools.__all__` from the package root. Use
`Project.from_config()` for a checked project or `Project.open(path, source=...)`
for explicit paths. Pass typed steps to `Project.workflow()` and use
`project.snapshots()` for checkpoint records. Keep raw COM objects, private
transport and implementation modules out of wrappers.

## Preserve the original error

For native operations, record both lifecycle checks before raising. This
example expects a completed isolated session with no dialogs. It leaves the
original operation error intact when Excel also failed to close.

```python
import logging

from xlvbatools import OperationResult


def checked_native(result: OperationResult):
    diagnostics = result.diagnostics
    excel = diagnostics.cleanup
    worker = diagnostics.worker_exit
    excel_ok = excel is not None and excel.is_clean
    worker_ok = worker is not None and worker.is_clean
    logging.info(
        "request=%s phase=%s success=%s excel_clean=%s worker_clean=%s dialogs=%d",
        result.request_id, result.phase, result.success, excel_ok, worker_ok,
        len(diagnostics.dialog_events),
    )
    output = result.require_success()
    result.require_clean_shutdown()
    if not worker_ok or diagnostics.dialog_events:
        raise RuntimeError(f"Review worker exit or dialogs for {result.request_id}")
    return output
```

Check the returned typed output against the actual requirement. For offline
`project.lint_source()` inspect findings even on failure and use
`require_success()` without demanding an Excel report. In JSON the derived
`is_clean` properties are absent. See the [raw fields](../skills/xlvba-toolchain/SKILL.md).

## Test the boundary

- Inject an `Executor` double into `Project` to test request arguments, save
  policy, partial results and exceptions. Include a successful operation with
  forced Excel termination and a clean Excel report with an unreaped worker.
- Use a disposable workbook for native checks. Only an operation-owned PID
  may be cleaned up, by xlvbatools itself. A thread timeout cannot stop COM.
- Keep fixtures and logs in temporary storage. A consumer tests its own
  wrapper against its pinned package. Keep library qualification separate.
- When invoking the CLI, pass arguments as a list. Retain stdout on nonzero
  exits and parse its JSON separately from stderr. Do not add a retry loop.
