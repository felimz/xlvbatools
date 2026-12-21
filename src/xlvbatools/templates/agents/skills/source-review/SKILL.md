---
name: source-review
description: "Reproduce a VBA lint finding, check callers, compare reviewed baselines and preview formatting offline."
---

# Review exported VBA without Excel

Use the full exported tree so cross-module declarations participate in the
analysis. Pass `--source` explicitly. Bare `lint` can fall back to a workbook
when the configured source is absent. Do not refresh an export over edits to
investigate a warning.

```powershell
xlvba lint --source vba_source
xlvba search CalculateTotal --source vba_source
xlvba graph --source vba_source --graph-format json
```

1. Record the rule, severity, module, procedure and line. Use the actual
   symbol in `search`. Trace expressions, qualified calls, line continuations
   and callbacks. A missing graph edge alone cannot prove dead code.
2. For a suspected false positive, reduce to a declaration and real caller.
   Keep a second uncalled procedure as a control. Compare results with and
   without the call. Preserve working code until the evidence supports a fix.
3. For a code change, rerun the full source check. Use repeatable `--rule`
   or `--severity` for triage. A filtered pass covers only selected findings.

## Check regressions

```powershell
xlvba lint --source vba_source --baseline .xlvba/lint-baseline.json --new-only
```

Compare the **returned issues**, including warnings, with project policy.
An empty regression set can coexist with older findings. Create or refresh
a reviewed baseline with `--write-baseline PATH` only when intended. Review
added and removed findings before replacing the tracked file. Retain all
execution and cleanup failures.

## Format or escalate only as needed

For formatting, preview `xlvba fmt --source vba_source --dry-run`, limit the
write to the requested files, review the diff and lint again. For compiler
evidence, use `xlvba lint --workbook workbook/Model.xlsm --timeout 240` on the
intended synchronized copy. This checks the workbook's current VBA. Treat
`CT001` as a compile failure or an unverifiable compile check and inspect
its details. A single successful macro cannot establish compilation.
