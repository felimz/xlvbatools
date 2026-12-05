# Testing

The default xlvbatools test command is intentionally fast and offline:

```powershell
.venv\Scripts\python.exe -m pytest
```

It does not start Excel, build a wheel, run lifecycle stress loops, scan a
workbook directory, or invoke a downstream project's tests. Use the smallest
tier that can prove the change, then expand deliberately before release.

For named tiers, the repository runner is the preferred interface:

```powershell
.venv\Scripts\python.exe scripts/test.py fast
.venv\Scripts\python.exe scripts/test.py excel-smoke
```

The runner invokes the same pytest markers shown below, but captures child
output in a seekable temporary file. This prevents an Excel descendant from
retaining a console pipe and hiding pytest's final exit status. In detached or
externally supervised environments, add `--log-file PATH` to persist the full
transcript and `TEST_RUNNER_EXIT_CODE` even if the terminal disconnects.

## Test tiers

| Tier | Marker | What it proves | Command |
| --- | --- | --- | --- |
| Fast default | `unit` and `integration` | Pure behavior plus short offline subprocess boundaries | `.venv\Scripts\python.exe -m pytest` |
| Unit | `unit` | Isolated in-process behavior | `.venv\Scripts\python.exe -m pytest -m unit` |
| Offline integration | `integration` | Multi-component and worker-protocol behavior without Excel | `.venv\Scripts\python.exe -m pytest -m integration` |
| Excel smoke | `excel and smoke` | Short public-API and worker lifecycle checks | `.venv\Scripts\python.exe scripts/test.py excel-smoke` |
| Excel acceptance | `excel and not stress` | Disposable live-workbook behavior, dialogs, screenshots, and cleanup | `.venv\Scripts\python.exe scripts/test.py excel --workers 3` |
| Excel stress | `excel and stress` | Sequential native-session replay plus repeated operations in one long-lived parent interpreter | `.venv\Scripts\python.exe scripts/test.py stress --workers 3` |
| Excel combined | `excel` | Combined live Excel acceptance and stress tiers with shared batched fixtures | `.venv\Scripts\python.exe scripts/test.py excel-all --workers 3` |
| Distribution | `distribution` | PEP 517 wheel install and use in a fresh consumer environment | `.venv\Scripts\python.exe scripts/test.py distribution` |
| External acceptance | `external` | An explicitly supplied downstream workbook | See below |

The `stress` and `smoke` markers are secondary scheduling labels. Every test
must have exactly one primary marker: `unit`, `integration`, `excel`,
`distribution`, or `external`. Collection fails if the taxonomy is missing or
ambiguous. A test using a live Excel fixture must belong to `excel`.
Collection also rejects a smoke test that uses a heavyweight runtime, compile
error, duplicate-declaration, or startup-event fixture, and rejects any test
marked as both smoke and stress. This keeps the PR gate fast by construction.

The maintained test-by-test inventory, Lowest Feasible Layer decisions, and
migration record are in [test-suite-audit.md](test-suite-audit.md). The fast
suite also resolves every `xlvbatools` symbol imported by tests, catching stale
or orphaned imports without starting Excel.

## CI scheduling

Pull requests and pushes to `main` run the three-case Excel smoke tier when the
repository has a registered `[self-hosted, Windows, Excel]` runner and the
repository variable `XLVBA_EXCEL_CI_ENABLED` is set to `true`. Without that
explicit opt-in, the native job is skipped instead of leaving every PR queued
indefinitely. Manual dispatch remains available for an intentionally started
runner. Offline CI uses the same PR/main event split, preventing every feature
branch commit from launching duplicate push and pull-request jobs.

The smoke cases use only the lightweight minimal workbook and cover session
lifecycle, conclusive compilation, and screenshot/data inspection. Full Excel
acceptance runs nightly when native CI is enabled, or on manual dispatch.
Stress remains an explicit manual option. This keeps feedback targeted while
preserving the complete native lifecycle gate on a predictable schedule.

## Downstream project separation

The library suite uses only synthetic workbooks created under pytest's
temporary directory. It never scans `sample_workbooks/`, another repository,
or a consumer project's test tree.

To validate a real consumer workbook, pass each path explicitly:

```powershell
.venv\Scripts\python.exe scripts/test.py external `
  --external-workbook C:\path\to\disposable\Model.xlsm
```

`--external-workbook` may be repeated. This opt-in test extracts the requested
workbook and runs xlvbatools' static linter and dependency graph against the
extracted source. It does not run the consumer project's pytest suite. The
consumer repository remains responsible for its own domain and workbook
acceptance tests against a pinned xlvbatools release.

## Coverage and release progression

Use the default suite for iteration and coverage:

```powershell
.venv\Scripts\python.exe -m pytest `
  --cov=xlvbatools --cov-report=term-missing --cov-fail-under=60
```

Before release, run Ruff and full-package mypy (`mypy src/xlvbatools`), then the
default, distribution, Excel acceptance, and stress tiers — or run the tracked
parallel release qualification harness (`scripts/qualify.py`), which overlaps
static checks, Python 3.11–3.15 wheel/sdist verification, and bounded parallel
Excel lanes. Use `--workers 3` on `scripts/test.py` to pre-build disposable
Excel fixtures once and partition desktop-UI screenshot tests into one serial
lane alongside parallel headless lanes. Use `--profile release` for a fast
pre-release stress pass (`10`/`5`/`5` iterations) or the default `--profile
soak` (`50`/`25`/`10` iterations) for full endurance qualification. Run external
acceptance in the downstream repository or with an explicitly supplied
disposable workbook; never make it an implicit upstream release dependency.

Live tests own only the worker and Excel PIDs they create. A passing live tier
must also contain no native finalizer diagnostics and leave no owned process
behind. Never use global Excel termination as test cleanup.
