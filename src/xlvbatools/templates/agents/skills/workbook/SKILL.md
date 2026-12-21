---
name: workbook
description: "Read bounded Excel ranges, assess native screenshots or verify a persisted cell or name change."
---

# Inspect the requested cells

For native operations, apply the [workbook safeguards](../../AGENTS.md) and check [Excel and worker exit](../xlvba-toolchain/SKILL.md).

Start with the smallest range that answers the question. For a data request,
read the values and formulas directly. Use the second command when appearance
also matters. One combined request keeps the evidence in the same session.

```powershell
xlvba dump --sheets Input --range B2:D8 --data --timeout 90
xlvba dump --sheets Input --range B2:D8 --data --screenshot --timeout 90
```

- Check workbook identity, sheet, bounds, formulas, values and Excel errors.
  Distinguish a blank cell from zero or a failed read. Use `--rich-text` with
  `--data` for partial formatting only. The number of runs per cell is bounded.
- Keep Hidden and VeryHidden sheets excluded unless explicitly requested with
  `--include-hidden-sheets`. Retain native gridlines unless a different display
  is part of the task. Avoid sharing unrelated cells or local paths.
- Review the actual image against the range. Reject `render_content_mismatch`
  or `screenshot_capture_failed` even if a PNG exists. Save the affected
  sheet, `screenshot_diagnostics` or `error.details`, including attempt metrics.
  Report reliable data and missing visual evidence separately.

## Persist only an intended edit

`modify` saves changes and has no dry run. For an in-memory calculation use
the [workflow guide](../excel-workflow/SKILL.md) on a trusted copy instead. For a
persistent change, inspect the original cell, check the surrounding formulas
and keep a verified checkpoint. The following example sets one numeric input.

```powershell
xlvba modify --sheet Input --cell B2 --value 42 --timeout 120
```

Check the outcome and lifecycle before continuing. Read the saved range back
with the first command above and compare with the expected value and neighbor
cells. For a formula use `--formula` and verify both expression and result.
Numeric-looking `--value` inputs can be converted to numbers. Protect leading
zeros in identifiers. For a name change, verify its scope and reference,
including its effect on callers. Report a failed readback before any new write.
