---
name: vba-debug
description: "Triage existing Excel and VBA evidence, including compile errors, dialogs, timeouts, failed opens and forced shutdown."
---

# Diagnose from the first failing result

For native operations, apply the [workbook safeguards](../../AGENTS.md) and check [Excel and worker exit](../xlvba-toolchain/SKILL.md).

Preserve the exit code, original JSON and relevant artifacts privately.
Record the operation, `request_id`, `phase`, error code and message, elapsed
time, `diagnostics.progress` and any dialogs. Redact paths, inputs or workbook
content before sharing. A missing envelope calls for inspecting stderr and
the launch context before inferring what ran.

## Locate the first failure

| Evidence | Next check |
| --- | --- |
| Setup or `named_range_setup` | Verify resolved paths, workbook identity, named ranges and typed values. |
| Damaged workbook or open error | Preserve the original file. Verify the expected rejection and graceful cleanup separately. |
| `CT001` or `compile_error` | Distinguish an unavailable compiler from compiler output. Check module and location against the same export and workbook. |
| `runtime_error` | Trace the VBA error number and description to inputs and the failing procedure. |
| `msgbox` or `file_dialog` | Locate the interaction in source and provide an unattended path. Keep startup events suppressed during repairs. |
| Timeout or partial workflow | Check the last step and phase, saved state and external effects. Reconcile before any new execution. |
| Capture error | Keep per-attempt evidence from [inspection](../workbook/SKILL.md). |

## Separate Excel shutdown from worker exit

Check the [two lifecycle reports](../xlvba-toolchain/SKILL.md) even
after an expected error. Forced termination fails graceful shutdown even
when no process remains. A missing report before launch is different from
lost evidence after ownership.

- Compare `cleanup.details` timings. `shutdown_seconds` includes teardown,
  `quit_call_seconds` covers Quit, and `exit_wait_seconds` covers the initial
  wait after Quit. Compare only that wait with `grace_period_seconds`.
  Increasing the overall deadline does not extend the exit grace period.
- Inspect `cleanup.details.shutdown_diagnostics` when present for startup
  activity, phase timings and process evidence. For a justified, disposable
  reproduction request `XLVBA_SHUTDOWN_DIAGNOSTICS=1` for that process only.
  Keep original timings separate from the diagnostic run.
- The executor alone may retry a proven worker startup failure before Excel
  ownership, at most twice total under one deadline. If `attempt_count` is
  two, inspect both `diagnostics.attempts` entries and the retry reason.
  Never automate replay at or after `session_start`, including on timeout.

Prefer a reduced offline reproducer. When a native reproduction is necessary,
change one input on a disposable copy and set an explicit deadline. Reserve
`xlvba debug` for requested interactive Excel and VBE work. Close with the
observed cause or uncertainty, outstanding side effects and the smallest
check that could establish recovery.
