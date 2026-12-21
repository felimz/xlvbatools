---
name: get-started
description: "Verify the project environment, workbook target and installed agent guidance without launching Excel."
---

# Establish the target once

Work from the project root. Examples use PowerShell, a local virtual
environment and sample paths. Substitute actual paths before running them.
Use the project's lock file or approved exact wheel URL and SHA-256.
For a source dependency pin a reviewed full commit. Do not replace a
working environment just to install guidance.

```powershell
$xlvba = ".\.venv\Scripts\xlvba.exe"
& $xlvba version
& $xlvba help lint
```

Check `python_executable`, `package_path`, `version`, `distribution_version`
and `version_mismatch` in `data`. Resolve discrepancies before certifying
a release. Record the result, worker, workflow and lint baseline versions
independently when debugging incompatibility.

## Choose one setup path

| Existing state | Action |
| --- | --- |
| No package | Use the project interpreter to install the approved dependency. Verify `version` again. |
| New project | `xlvba init --workbook workbook/Model.xlsm --agents` creates config and guidance. Check paths in `xlvbatools.toml`. |
| Configured project | `xlvba agents install` copies missing guidance. Review `skipped` for local variants. |
| Customized templates | Stage the new files with `xlvba agents install --destination PATH` in an empty temporary directory. Compare and merge deliberately. `--force` overwrites matching files. |

The default destination is `.agents/`. Installation leaves root instruction
files alone. For clients that load only root instructions, add a pointer in
the project's existing instructions to `.agents/AGENTS.md` for Excel/VBA work.
Keep the entire bundle together so the skill can resolve its links.

## Verify without Excel

Default stdout is one JSON result envelope. Keep the process exit code
alongside it. Use `xlvba help` for the catalog and `xlvba COMMAND --help` for
terminal usage. In other guides `xlvba` means the same project-local command.

```powershell
$raw = & $xlvba lint --source workbook/vba_source
$exitCode = $LASTEXITCODE
$result = $raw | ConvertFrom-Json
$result.operation, $result.success, $exitCode
```

Use an existing export. If there is none, follow [VBA sync](../vba-edit/SKILL.md)
before source lint. A wrapper can use the same configuration.

```python
from xlvbatools import Project

project = Project.from_config()
result = project.lint_source()
issues = result.require_success()
```

## Choose the next action

For a planned injection use `xlvba inject --dry-run --timeout 120` after
checking direction and scope. For an authorized macro test use explicit
inputs such as `--named-range InputValue=42` and `--no-save`. See
[execution](../excel-workflow/SKILL.md) for examples and save behavior.
