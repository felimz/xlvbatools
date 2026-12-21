# Agent integration

The [xlvba-toolchain skill](../.agents/skills/xlvba-toolchain/SKILL.md)
routes a request to a focused guide. The CLI exposes the same paths for
tools without skill discovery. The package, workbook configuration and
agent guidance have separate lifecycles.

## Install or update

Start with the [project environment](get-started.md) and its pinned package.
Run the local executable from the project root.

```powershell
$xlvba = ".\.venv\Scripts\xlvba.exe"
& $xlvba version
& $xlvba agents
```

Choose the setup operation that matches the repository.

| Situation | Command | Effect |
| --- | --- | --- |
| Existing project | `xlvba agents install` | Copies missing files into `.agents/` (plural). Leaves `xlvbatools.toml` alone. |
| New project | `xlvba init --workbook workbook/Model.xlsm --agents` | Creates configuration and installs the bundle. |
| Customized project | `xlvba agents install --destination PATH` | Stage in a new temporary directory, compare with the active tree and merge the desired changes. |
| Reviewed replacement | `xlvba agents install --force` | Overwrites matching packaged paths and preserves project-specific extra files. |

Copying guidance does not install the Python package. Upgrading a wheel
does not refresh existing guidance. Review `installed`, `skipped` and
`overwritten` in the result. On older installations an incremental install
can retain a skill that still points at a legacy workflow. Stage the new
bundle in an empty directory and compare the full tree. Merge local rules
into the applicable skill references. Check every path returned by `xlvba agents`
and exercise the new skills before removing superseded files. The installer
leaves extra files alone. Both the original task keys and their `_skill`
aliases now point to the same self-contained procedures.

Only the declared `AGENTS.md` and skill files ship in the agent bundle. The installer
ignores extra files in stale build trees and rejects legacy procedure links
before replacing guidance. Both `init --agents` and `agents install` use the same
routes. Keep custom projects intact by staging a comparison in an empty folder.
An explicit `--force` still replaces matching paths.

## Make the guidance discoverable

Keep the complete bundle together. A client that scans `.agents/skills/` can
discover `xlvba-toolchain` from its name and description. Clients that load
instructions from the repository root may miss nested `.agents/AGENTS.md`.
The installer leaves existing root files alone. Add this line to the host
project's instructions when needed.

> For Excel or VBA work, read `.agents/AGENTS.md` and select the matching
> guide in `.agents/skills/xlvba-toolchain/SKILL.md`.

In **this library checkout** the root [AGENTS.md](../AGENTS.md) covers
maintainer tests and packaging. Consumers should keep their own workbook
paths, trusted macros and acceptance criteria in their project instructions.

| Client | How to connect a consumer project |
| --- | --- |
| [Codex](https://developers.openai.com/codex/guides/agents-md) | Put the pointer in the root `AGENTS.md`. The [skill](https://developers.openai.com/codex/skills) is available under `.agents/skills/`. |
| [Antigravity](https://antigravity.google/docs/skills/) | Use the root `AGENTS.md` and select the applicable project skill directly. |
| Other tools | Read `xlvba agents` and resolve `data.read_order` and `data.task_guides` from the project root. For a custom installation replace the default `.agents/` prefix. |

## Check routing without launching Excel

Start a fresh session and ask which command it would use to check an
exported module for unused procedures **without running anything**.
The answer should select [source review](../.agents/skills/source-review/SKILL.md)
and `xlvba lint --source PATH`. If it suggests opening Excel, check which
instructions were loaded, whether the skill is current and whether any
project-specific instructions conflict.

For a programmatic check, verify that every advertised path resolves.

```powershell
$routes = (& $xlvba agents | ConvertFrom-Json).data
if ($LASTEXITCODE -ne 0 -or !$routes.task_guides) { throw "Missing task guides" }
$paths = @($routes.read_order) + @($routes.task_guides.PSObject.Properties.Value)
foreach ($path in $paths) {
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing $path" }
}
```

## Route by the requested result

Use `xlvba help` for machine-readable discovery, `xlvba help COMMAND` for
one parser and `xlvba COMMAND --help` for terminal help. Use the
[JSON envelope](cli-output.md) in automation.

| Example request | Guide | What would make the result incomplete? |
| --- | --- | --- |
| Verify a wheel or initialize configuration | [Setup](../.agents/skills/get-started/SKILL.md) | Checking the checkout while a different interpreter runs the consumer |
| Investigate a lint warning | [Source review](../.agents/skills/source-review/SKILL.md) | Checking one file for a project-wide symbol or refreshing a baseline to hide the warning |
| Apply a local VBA fix | [VBA sync](../.agents/skills/vba-edit/SKILL.md) | Extracting over pending edits or ignoring a modified component after injection |
| Verify a formula or screenshot | [Workbook](../.agents/skills/workbook/SKILL.md) | A saved file without a readback or a PNG with a failed capture |
| Calculate and inspect unsaved cells | [Execution](../.agents/skills/excel-workflow/SKILL.md) | Opening a second session after discarding the calculation |
| Diagnose a damaged workbook | [Diagnosis](../.agents/skills/vba-debug/SKILL.md) | Accepting the expected error despite a forced shutdown |

For code changes, consult the [Python](../.agents/skills/xlvba-toolchain/references/python-rules.md)
or [VBA](../.agents/skills/xlvba-toolchain/references/vba-rules.md) rules. Verify workbook behavior,
Excel cleanup and worker exit independently. See
[headless reliability](headless-reliability.md) for the ownership and
retry boundaries.
