---
trigger: model_decision
description: Edit exported VBA modules, document classes and forms for predictable headless Excel execution.
---

# VBA changes that survive a round trip

## Keep the workbook contract

- Trace callers, workbook events, assigned buttons and named callbacks before
  changing visibility, signatures or module names. A reference can live
  outside the exported source. Preserve public entry points unless the task
  includes their consumers.
- Retain module attributes, document code names and the export manifest.
  Keep UserForm `.frm` and binary `.frx` together. Edit document modules in
  place. Leave conversion between UTF-8 source and the VBE ANSI code page to
  xlvbatools. Check representability of new literals and comments.
- Use `Option Explicit`. Declare each variable's type before executable code.
  Qualify ranges and both ends of a `Cells` expression with the intended
  worksheet. Use `ThisWorkbook` only when the code host owns the data.

## Make unattended behavior observable

- Pass inputs explicitly. Guard prompts and file pickers with an explicit
  interactive path, using `Application.UserControl` where appropriate.
  Raise a descriptive error for missing required input in unattended runs.
- Save the previous application state before changing calculation, events
  or screen updates. Restore it on success and failure. Capture `Err.Number`,
  `Err.Source` and `Err.Description` before cleanup and re-raise the original
  failure. Limit `On Error Resume Next` to one expected operation, check
  `Err` immediately and reinstate the handler.
- Keep startup events suppressed during source operations. Never run `taskkill /im EXCEL.EXE` or attach to a user's open workbook.

Verify the changed behavior and a meaningful failure case using the
[edit procedure](../workflows/vba-edit.md). If only source review was
requested, stop at [offline analysis](../workflows/source-review.md).
