# xlvbatools

Reliable, isolated Excel/VBA automation for Python projects.

xlvbatools gives downstream applications one small API for workbook
inspection, macro execution, one-session workflows, VBA source
synchronization, linting, and targeted modification. Every Excel-backed call
runs in a separately tracked process; raw COM objects never cross into the
caller.

## Install

```powershell
python -m pip install https://github.com/felimz/xlvbatools/releases/download/v1.5.9/xlvbatools-1.5.9-py3-none-any.whl
```

Python 3.11 through 3.15 are supported. On Windows, use
`py -3.15 -m venv .venv` to create a Python 3.15 environment. Excel-backed
operations require desktop Excel on Windows. Source linting and source-code
utilities do not require Excel.

Version 1.5.9 upgrades rejected-open and short-lived startup settling to
burst-aware continuous-quiet + thread-count stability monitoring (requiring
1.5s of continuous quiet after any detected Office startup burst instead of a
single 250ms sample, while preserving 0.0s overhead on normal workflows), and
extends shutdown diagnostics with full burst-tail sample histories, explicit
process vs. post-dispatch timing origins, Office module versions, mid-wait vs.
pre-terminate thread-ID and stack deltas, and diagnostic thread-perturbation
checks.
Version 1.5.8 settles rejected-open and ultra-short Excel sessions past
Office's deferred post-startup background initialization bursts before calling
`Application.Quit` (measured from `DispatchEx` completion with zero overhead on
normal workflows), fixes spurious `Calculation` `#N/A` (`-2146826246`) readings
when zero workbooks are open, and adds phase timing, `ShutdownGate` hold-time,
and mid-wait vs. pre-terminate process snapshot delta diagnostics.
Version 1.5.7 coordinates concurrent `Application.Quit` teardown across parallel
workers in the same Windows logon session to eliminate shared Office telemetry
shutdown contention (`MsoAria.dll`), hardens worker temp-directory cleanup
against transient file locks, and adds failure-triggered (and opt-in
`XLVBA_SHUTDOWN_DIAGNOSTICS=1`) PID-scoped shutdown diagnostics with zero COM
proxy retention.
Version 1.5.6 fixes parallel Excel shutdown forced terminations by opening
non-saving macro/workflow sessions read-only with `Notify=False`, retrying
transient `RPC_E_CALL_REJECTED` responses during teardown, restoring immediate
post-open settling, and catching Excel SDM/`NUIDialog` modals in the PID-scoped
watchdog.
Version 1.5.5 fixed a false unused-procedure warning (`DC003`) when a
declaration and a call share a VBA line, as in `Dim x As Long: x = GetCount()`.
Version 1.5.4 fixes VBA extract/inject, watchdog dialog capture, hidden-sheet
inspection, static analysis, snapshot archive safety, and CLI/config edge cases,
adds event-driven shutdown and worker waits, expands `mypy` to the full package,
and introduces parallel live Excel lanes and `scripts/qualify.py`.
Version 1.5.1 improved Excel shutdown after a failed workbook open and
reported how long Excel takes to exit after the worker calls Quit. Version
1.5.0 added binary UserForm transfer and exposed supported VBA Function
values in `result.data.details["return_value"]`.
Projects with a lint baseline should review findings after upgrading because
several rule messages and severities have changed.

For a complete copy-ready setup in PowerShell and Python, including common
flags and result handling, start with [Get started](docs/get-started.md).

## Python API

Use a repository configuration:

```python
from xlvbatools import Project

project = Project.from_config()

inspection = project.inspect(
    ["Input"],
    cell_range="B91:K99",
    include_data=True,
    include_screenshots=True,
    timeout=60,
)
inspection.require_success()
inspection.require_clean_shutdown()

macro = project.run("OnCalculate", timeout=120, save=False)
macro.require_success()
macro.require_clean_shutdown()
```

Or construct a project directly:

```python
project = Project.open(
    "workbook/MyModel.xlsm",
    source="workbook/vba_source",
)
```

The public workflow methods are:

- `inspect`
- `run`
- `workflow`
- `list_components`
- `extract`
- `inject`
- `diff`
- `lint_source`
- `lint_workbook`
- `modify`
- `snapshots`

Every operation returns `OperationResult`. Its data uses immutable public
models such as `MacroOutput`, `ExtractionOutput`, `InjectionOutput`,
`ComponentDiff`, and `ModificationOutput`; no worker dictionaries escape into
application wrappers. Results also contain structured errors, artifacts,
timing, dialog diagnostics, exact worker and Excel PIDs, and cleanup reports.
Automatic retry evidence is typed under `diagnostics.attempts`; the executor
allows at most two total attempts under one timeout and never startup-retries
after the durable `session_start` boundary. `to_dict()` is the versioned JSON
form.

`project.snapshots()` returns a typed `SnapshotService`. It creates immutable
`SnapshotRecord` values and persists metadata with atomic writes and
crash-safe file locking. Restores check the saved workbook and stage the VBA
source before changing either live copy. Exported UserForms include their
binary resources alongside the editable source.

Only names in `xlvbatools.__all__` are public. The implementation subpackages
are private worker backends and should not be used by application wrappers.

## CLI

Choose individual commands for the task. Before syncing an existing project,
[compare both copies](.agents/skills/vba-edit/SKILL.md) and keep a checkpoint.
Run macros only on trusted workbooks. Review lint findings before updating
a baseline.

```powershell
xlvba init --workbook workbook/Model.xlsm --agents
xlvba extract --list --timeout 120
xlvba snapshot create --desc "before change"
xlvba inject --dry-run --timeout 120
xlvba diff --comparison vba --summary --timeout 120
xlvba lint --source vba_source --severity ERROR --severity WARNING
xlvba lint --source vba_source --baseline .xlvba/lint-baseline.json --new-only
xlvba run OnCalculate --named-range InputValue=42 --no-save --timeout 120
xlvba workflow --file workflow.json --no-save --timeout 240
xlvba dump --sheets Input --screenshot --range B91:K99 --timeout 90
xlvba dump --sheets Input --data --rich-text --range A1:K100 --timeout 90
xlvba modify --sheet Input --cell C33 --value 42 --timeout 120
xlvba search "FileCount"
xlvba fmt --dry-run
xlvba graph
xlvba version
```

Discover the interface without scraping presentation text:

```powershell
xlvba --help          # conventional terminal help
xlvba help            # versioned JSON command catalog for agents
xlvba help extract    # JSON discovery for one command
xlvba extract --help  # complete options and copy-ready examples
```

Install the packaged agent guidance into an existing repository with
`xlvba agents install`. For a new repository, `xlvba init --agents` initializes
the configuration and installs the guidance together. The exact destination is
`.agents/` (plural). Installation is incremental: missing packaged files are
copied, existing files and project-specific extras are preserved, and only an
explicit `xlvba agents install --force` overwrites packaged file paths.
Run `xlvba agents` to find the guide for a specific task. See
[agent integration](docs/agent-integration.md) for project discovery,
updating customized guidance and checking the installation without Excel.

All Excel-backed CLI commands use the same `Project` and executor as the Python
API. Every non-interactive command emits one complete `OperationResult` JSON
envelope to stdout by default. Request presentation output explicitly with
`--text`, `--table`, or `--output-format text|table`.

`xlvba graph --graph-format mermaid --text` renders Mermaid text. Graph payload
format and CLI presentation format are separate choices. The intentionally
interactive `xlvba debug` command remains text-based.

Hidden and VeryHidden worksheets are excluded from inspection by default. Use
`--include-hidden-sheets` only when hidden sheets are intentionally required.
Partial rich-text font runs are opt-in through `--rich-text` or
`include_rich_text=True`; collection is bounded per cell.
Headless screenshots copy Excel's own worksheet and heading pixels without
chart transfer, image resizing, or font recreation. Larger ranges are tiled
using native pixel boundaries. Python callers can inspect
`InspectionOutput.screenshot_diagnostics`; CLI JSON includes native DPI, zoom,
tile geometry, sampled grid style, capture attempts, and image validation.

Screenshots preserve the workbook's native gridlines by default. Choose
`gridlines="forced"` to overlay every cell boundary, `"off"` to hide gridlines,
or `GridlineOptions(mode="custom", color="#808080", opacity=0.3,
style="dashed")` to style the overlay. The CLI equivalents are
`--gridlines native|forced|off|custom` and the `--gridline-*` styling flags.
`include_headers=False` / `--no-headers` hides row/column headings independently.
See [screenshot rendering](docs/dumper-and-modifier.md#screenshot-rendering).

VBA differencing is token-aware by default: code identifier case and
insignificant token spacing are equivalent, while literals and comments remain
exact. Use `--comparison text` only when a raw case-sensitive line diff is
required. Lint supports repeatable severity/rule filters plus versioned,
line-stable baselines and `--new-only` regression output.

## Architecture

```text
Python wrapper ─┐
                ├─> Project ─> OperationRequest ─> IsolatedExecutor
CLI command ────┘                                      │
                                                       v
                                         one owned worker per attempt
                                                       │
                                                       v
                                              one owned Excel PID
                                                       │
                                                       v
                                                OperationResult
```

The parent tracks only the worker it created and the Excel PID reported by that
worker. Timeouts and cleanup never terminate Excel by image name and never
select an unrelated desktop instance. A single automatic replay is possible
only for a proven pre-Excel worker-start failure; callers must not add another.

Graceful shutdown services pending COM callbacks within the cleanup deadline
and verifies process termination. Forced termination remains an unclean result.

Related macro, range-write, and inspection steps can use `Project.workflow()`
to share one workbook open and one owned Excel PID. A workflow is fail-fast,
uses one overall timeout, saves only once after complete success when requested,
and is never replayed after `session_start`. See
[One-session workflows](docs/workflows.md).

Static linting uses one whole-project symbol index for both extracted files and
live workbooks, so cross-module public declarations resolve consistently.

## Configuration

```toml
[xlvbatools]
workbook = "workbook/MyModel.xlsm"
vba_source = "workbook/vba_source"
snapshots_dir = "snapshots"
log_dir = "logs"

[xlvbatools.snapshots]
rolling_limit = 10

[xlvbatools.backups]
limit = 5

[xlvbatools.lint]
disabled_rules = []
```

Paths are resolved relative to `xlvbatools.toml`, not the caller's current
directory.

## Versioning

Version 1.0.0 establishes the intentional public API. See
[Versioning and releases](docs/versioning.md) and [CHANGELOG.md](CHANGELOG.md).

## Development

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install --upgrade --constraint requirements/security-constraints.txt pip setuptools wheel
.venv\Scripts\python.exe -m pip install --requirement requirements-dev.txt
.venv\Scripts\ruff.exe check src tests scripts
.venv\Scripts\mypy.exe src/xlvbatools
.venv\Scripts\python.exe -m pytest
.venv\Scripts\python.exe scripts/test.py excel-smoke
.venv\Scripts\python.exe scripts/test.py excel --workers 3
```

See [CONTRIBUTING.md](CONTRIBUTING.md) and
[testing](docs/testing.md), then use
[release validation](docs/release-validation.md) for the full gate. Plain
`pytest` is the fast offline suite; live Excel, stress, distribution, and
external workbook acceptance are explicit opt-ins.

Documentation:

- [Get started](docs/get-started.md)
- [Python API](docs/api-reference.md)
- [One-session workflows](docs/workflows.md)
- [Agent integration](docs/agent-integration.md)
- [Inspection and modification](docs/dumper-and-modifier.md)
- [Linting and formatting](docs/lint-and-format.md)
- [Headless reliability contract](docs/headless-reliability.md)
- [Internal worker protocol](docs/worker-protocol.md)
- [Dialog watchdog architecture](docs/watchdog-architecture.md)
- [Versioning and releases](docs/versioning.md)
- [Machine-first CLI output](docs/cli-output.md)
- [Testing](docs/testing.md)
- [November 2026 code review](docs/code-review-2026-11-30.md)
- [Test suite inventory and LFL audit](docs/test-suite-audit.md)
- [Release validation](docs/release-validation.md)
- [XL-18 shutdown investigation](docs/xl18-shutdown.md)

## License

MIT
