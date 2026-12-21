---
name: xlvba-toolchain
description: Use xlvba or xlvbatools.Project to lint and sync exported VBA, inspect or modify Excel workbooks, run trusted macros, and diagnose isolated Excel failures. Use for xlvbatools setup and Python wrappers. Skip unrelated spreadsheet and CSV work.
---

# Choose the smallest useful check

Read the [operating rules](../../AGENTS.md) once. Match the requested outcome
below. Open only the matching guide and any rules for code you actually edit.
Paths are relative to this file. For an incomplete or older bundle, stage `xlvba agents install --destination PATH` in a fresh directory and compare before merging local changes.

| Request | Start here | Evidence to return |
| --- | --- | --- |
| Set up a project or check a version | [Setup](../get-started/SKILL.md) | Resolved package, config and target |
| Review a warning, trace calls, format source | [Source review](../source-review/SKILL.md) | Reproduction, affected symbols and remaining findings |
| Extract, reconcile, inject or verify VBA | [VBA sync](../vba-edit/SKILL.md) | Direction, checkpoint, component differences |
| Read cells, capture a range or persist an edit | [Workbook inspection and edits](../workbook/SKILL.md) | Relevant values, verified image or saved readback |
| Run a macro or share state across steps | [Excel execution](../excel-workflow/SKILL.md) | Expected outputs, step status and save decision |
| Investigate errors, hangs or forced shutdown | [Diagnosis](../vba-debug/SKILL.md) | First failure, side effects and cleanup |
| Write a wrapper or change VBA | [Python rules](references/python-rules.md) or [VBA rules](references/vba-rules.md) | A focused regression check |

## Interpret one operation at a time

Use `xlvba help COMMAND` to discover the installed flags. Place options after
the owning command and bound native operations with `--timeout`. Parse the
default JSON and retain the exit code. Reserve `--text` and `--table` for people.

1. Check `success`, `error`, warnings and the task-specific data. A successful
   diff can contain changes. A successful lint can contain warnings.
2. For a completed isolated Excel session, require both reports below.
   Offline operations have no such requirement. Missing evidence after a
   possible launch leaves cleanup unverified.
3. Inspect unexpected `diagnostics.dialog_events` and keep the `request_id`.
   On failure, start diagnosis from that result before launching anything else.

| JSON field under `diagnostics` | Required evidence |
| --- | --- |
| `cleanup` | Owned `pid`, `quit_requested` and `exited_gracefully` true. No `force_terminated`, `worker_terminated`, `still_running`, `workbook_close_error` or `workbook_save_error` |
| `worker_exit` | Worker `pid`, `exited` and `reaped` true. Both `force_terminated` and `still_running` false |

For an interrupted task, leave the target, last completed step, checkpoint ID,
pending writes and next safe check. Reuse existing evidence on resume.
