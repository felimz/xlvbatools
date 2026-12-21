---
name: excel-workflow
description: "Run a trusted macro or validate dependent input, calculation and inspection steps in one owned Excel session."
---

# Choose a session and save policy

For native operations, apply the [workbook safeguards](../../AGENTS.md) and check [Excel and worker exit](../xlvba-toolchain/SKILL.md).

Use [inspection](../workbook/SKILL.md) for a simple read. For execution, verify the
workbook and macro identity, required inputs, expected outputs and external
effects. Isolate files or services the macro can change. No-save controls
the library's final save only. VBA can perform its own writes.

## One macro

`run` defaults to saving. For a check, always specify `--no-save` or
`save=False`. Repeat `--named-range` for each input. Valid JSON values are
typed. Use `--visible` only for an intended visible run.

```powershell
xlvba run OnCalculate --named-range InputValue=42 --no-save --timeout 120
```

A separate read after a no-save run cannot see discarded changes. If the
answer depends on the in-memory result, use the shared session below **in
place of** the single run.

## Set inputs, calculate and observe

Adapt the example to the real sheets and expected result. Validate against
`xlvba help workflow`. Save this request as `workflow.json` in a scratch
directory and pass its path to the CLI.

```json
{
  "workflow_schema_version": "1.0",
  "steps": [
    {"id": "inputs", "kind": "modify", "sheet": "Input", "values": {"B2": 42}},
    {"id": "calculate", "kind": "macro", "macro": "OnCalculate"},
    {"id": "results", "kind": "inspect", "sheets": ["Results"],
     "cell_range": "B2:B4", "include_data": true, "include_screenshots": false}
  ]
}
```

```powershell
xlvba workflow --file workflow.json --no-save --timeout 240
```

The equivalent Python request uses [checked_native](../xlvba-toolchain/references/python-rules.md)
from the wrapper example.

```python
from xlvbatools import InspectStep, MacroStep, ModifyStep, Project

project = Project.from_config()
steps = [
    ModifyStep("inputs", "Input", {"B2": 42}),
    MacroStep("calculate", "OnCalculate"),
    InspectStep("results", ("Results",), cell_range="B2:B4", include_screenshots=False),
]
result = project.workflow(steps, timeout=240, save=False)
inspection = checked_native(result).step("results").data
```

## Verify

One deadline covers the request. Validation precedes launch. The first
failed step stops later steps, recorded as `not_run`. Inspect `failed_step_id`,
step status, progress and both lifecycle reports before diagnosing the cause.
Compare the observed results with the expected values. With `--save` the
library saves once after all steps succeed. Check `save_requested` and `saved`
and read back the persisted result. For any failure, account for external
side effects before considering another execution.
