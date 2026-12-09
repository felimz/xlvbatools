# Release validation

A release is accepted only after source, wheel, live Excel, process lifecycle,
and real-workbook checks pass from the repository `.venv`.

## Environment record

Before testing, record:

```powershell
.venv\Scripts\python.exe --version
.venv\Scripts\python.exe -m pip show xlvbatools pywin32 pytest
.venv\Scripts\xlvba.exe version
```

Excel-backed tests require Windows, desktop Excel, and Trust Center access to
the VBA project object model. Do not substitute an interpreter inherited from
an agent host.

## Python 3.15 compatibility

The [published 1.5.1 wheel](https://github.com/felimz/xlvbatools/releases/tag/v1.5.1)
passed all 519 upstream tests on Windows x64 with CPython 3.15.2, pywin32
312, Pillow 13.0.0, and desktop Excel. The run included 50 consecutive macro
calls and 25 workflows with owned-process cleanup checks. Tests imported the
installed wheel from the Python 3.15 environment. The wheel's SHA-256 digest
was `e3f993622c7f2ff2dcd2462ec2692fb5d9c7e73762ad30e73a4e9e59355d7f3b`.

## Validation tiers

```powershell
# Fast offline iteration suite. This is the default and starts no Excel.
.venv\Scripts\python.exe -m pytest

# Static quality and minimum offline coverage gates.
.venv\Scripts\ruff.exe check src tests scripts
.venv\Scripts\mypy.exe src/xlvbatools
.venv\Scripts\python.exe -m pytest --cov=xlvbatools --cov-fail-under=60

# Build-isolated wheel installed into a fresh consumer environment.
.venv\Scripts\python.exe scripts/test.py distribution

# Exact release artifacts. The output directory should be empty before use.
.venv\Scripts\python.exe -m build --sdist --wheel --outdir dist

# Short public Project and worker lifecycle smoke tests.
.venv\Scripts\python.exe scripts/test.py excel-smoke

# Full disposable-workbook live Excel coverage without long stress loops.
.venv\Scripts\python.exe scripts/test.py excel --workers 3

# Sequential native teardown plus 5 direct sessions, 50 Project.run
# operations, and 25 workflows (use --profile release for 10/5/5 fast gate).
.venv\Scripts\python.exe scripts/test.py stress --workers 3

# Complete upstream gate; external consumer workbooks remain separate.
.venv\Scripts\python.exe scripts/test.py all --workers 3

# One-command parallel release qualification (clean clone build, static checks,
# concurrent Python 3.11-3.15 wheel/sdist matrix, and parallel live Excel).
.venv\Scripts\python.exe scripts/qualify.py --profile soak --workers 3
```

See [Testing](testing.md) for marker ownership, expected scope, and the
downstream-project boundary.

The wheel test uses normal PEP 517 isolation, installs the wheel without
editable/source-path leakage into a fresh virtual environment outside the
repository, and verifies the public API plus package, result-schema, and
worker-protocol and workflow-schema versions. It also invokes the installed
`xlvba help` catalog and installs packaged guidance into a consumer `.agents/`
directory. Before publication, install the exact wheel from `dist` into a
second fresh environment and verify it reports the release version. Publish
that wheel and its matching source distribution without rebuilding them.

### Running the suite against the installed wheel

Build from a clean checkout of the proposed release commit. Install the wheel
and its development dependencies in a fresh virtual environment outside that
checkout. The pytest configuration normally adds `src` to the import path.
Override that setting for the installed-wheel run, including pytest processes
started by lifecycle tests. In PowerShell, with the consumer interpreter
assigned to `$candidatePython`, run the following from the clean checkout.

```powershell
$env:PYTEST_ADDOPTS = "-o pythonpath=."
try {
    & $candidatePython -c "import pathlib, sys, xlvbatools; p = pathlib.Path(xlvbatools.__file__); print(p); assert p.is_relative_to(sys.prefix)"
    if ($LASTEXITCODE) { throw "Installed package provenance check failed" }
    & $candidatePython scripts/test.py all --log-file test-results/installed-wheel.log
    if ($LASTEXITCODE) { throw "Installed wheel suite failed" }
} finally {
    Remove-Item Env:PYTEST_ADDOPTS
}
```

Retain the release commit, SHA-256 digest of each artifact, test counts, and
native Excel cleanup results with the release. Verify the published asset
digests against those recorded before upload.

## Real-workbook acceptance

Run at least one representative downstream workbook through the installed v1
surface from the consumer repository. The upstream helper requires an explicit
path and never scans a directory:

```powershell
.venv\Scripts\python.exe scripts/test.py external `
  --external-workbook C:\path\to\disposable\Model.xlsm
```

Acceptance requires:

- process exit code 0;
- no ERROR-severity lint finding;
- no false UV001 finding for cross-module public symbols such as `FileCount`;
- no CT001 compile finding;
- cleanup reports graceful exit without forced worker termination;
- no session-owned Excel or worker remains.

Use disposable copies for injection, deliberate compile/runtime failures,
infinite-loop timeouts, modal dialog fixtures, and destructive macro tests.

## UI and dialog checks

Compile validation must leave the VBE hidden and invoke command-bar control 578
only when it is resolved as `msoControlButton` (`Type=1`). The operation must
verify the requested workbook's exact VBProject before and after the command;
an unrelated workbook or add-in may never supply the result. Modal tests must
confirm multiline error capture, bounded dismissal, and PID scope. A separate
unrelated Excel instance must remain open during targeting and worker-timeout
tests.

Compile acceptance includes a valid minimal workbook, the current production
workbook, an undeclared-variable fixture with `CT001` location and dialog
evidence, and a duplicate-declaration fixture that retains `DV001` and cannot
become a false compile pass. Repeat valid and invalid cases in isolated workers
and require graceful Excel/worker cleanup with no remaining owned PID.

## Native teardown checks

A zero pytest exit code is insufficient when stdout or stderr contains native
finalizer evidence such as `Windows fatal exception`, `0x800706ba`, or
`0x80010108`. Sequential tests must inspect both streams and confirm child
COM proxies are released while Excel remains alive.

To investigate a delayed shutdown, reproduce both a successful macro and a
workbook-open error through the public worker. The failed-open regression
uses an invalid disposable workbook and checks that the original COM error
survives graceful cleanup. The stress test prints a JSON record for each
macro before checking its result, including the failing iteration.

```powershell
.venv\Scripts\python.exe scripts/test.py excel tests/test_macro_runner.py::test_open_error_releases_dispatch_proxies_before_quit
.venv\Scripts\python.exe scripts/test.py stress tests/test_macro_runner.py::test_open_error_releases_dispatch_proxies_before_quit -s --log-file test-results/failed-open-shutdown.log
.venv\Scripts\python.exe scripts/test.py stress tests/test_sequential_com.py::test_fifty_project_runs_retain_progress_and_cleanup -s --log-file test-results/macro-shutdown.log
```

Compare `quit_call_seconds` with `exit_wait_seconds` in the cleanup details.
The former measures the COM call and the latter measures the wait for process
exit after releasing the session's COM references. Record the grace period,
forced-termination flag, dialog events, and final process state when reporting
an overrun.

On December 4, 2026, all 50 consecutive successful macro calls exited
gracefully on their first attempt with the 20-second limit. The median
`Application.Quit` call took 0.7 ms. The subsequent process-exit wait
ranged from 2.63 to 2.94 seconds (median 2.83 seconds). The earlier v1.5.0
qualification recorded one overrun after a successful macro. These 50 runs
did not reproduce it, and the release record has no per-phase timings for
that iteration.

An invalid `.xlsm` provided a separate, reproducible case. The v1.5.0
worker requested Quit and force-terminated its owned process at the default
deadline in three of three initial runs. Clearing the failed COM call's
traceback references and releasing the session's COM apartment still left
two of three runs over the deadline. On a diagnostic copy with a 65-second
observation window, one of 16 processes exited naturally after 60.16 seconds.
Its Quit call had returned in 0.65 ms. During the delay, the Excel-calling
thread had no COM apartment, pywin32 reported zero live interfaces, and only
hidden windows remained in the owned process. The component responsible for
that interval is unknown.

The final failed-open path suppresses events and alerts and skips creation
of the blank shutdown workbook. In 24 consecutive trials, the owned process
exited within 2.43–2.63 seconds, before the diagnostic's seven-second cutoff.
A separate Windows Script Host control opened the same invalid file directly
through Excel COM and also observed 24 graceful exits. These measurements
were taken on Windows 11 with Python 3.14.4 and pywin32 312.

In the final alternating comparison with the shipping 20-second limit, all
three v1.5.0 workers force-terminated their owned Excel process. All six
updated workers exited gracefully, with process-exit waits of 2.44–3.13
seconds. Each run reported the original workbook-open error on its first
attempt. All nine owned PIDs were gone when checked after the comparison.

### VAL-02 — damaged workbook rejected, Excel process exceeds shutdown deadline

WA-OCEAN subsequently observed forced termination in two of three damaged-file
trials with the v1.5.2 wheel. Its saved failing result reported one rejected
open, no dialog, a 0.51 ms Quit call and a 20.00-second wait for the owned PID.
The worker then terminated Excel and exited. The open error was expected.
Forced termination failed the cleanup check.

The upstream reproducer writes the bytes `not an Excel workbook` to a disposable
`invalid.xlsm` and calls `Project.open(path).run("NeverRuns", save=False, timeout=60)`.
With the downstream Python 3.14.4 environment and installed wheel,
two of eight consecutive operations required termination. During another
series, a native stack capture of one overdue Excel process (Office
16.0.20625.20142) showed the main thread waiting in
`OfficeWebServiceApi::ServiceRequestHelper::CloseRequest` during Office
shutdown. A background request thread was acquiring a mutex in
`ServiceRequestHandler::SetOnlineContentOverride` while handling an error.
The capture identifies where Office waited. The request destination and the
owner of the lock are unknown.

The checkout applies Excel's existing 1.5-second initialization interval when
the open call raises. Two serial comparisons alternated the wheel and the
change in randomized order within each pair, using the same invalid file and
the shipping 20-second shutdown deadline.

| Comparison | Graceful exits with v1.5.2 | Graceful exits with the change |
| --- | ---: | ---: |
| Initial comparison | 27/30 | 30/30 |
| Repeat with the edited checkout | 20/20 | 20/20 |

All 100 operations preserved the original Excel error on the first attempt
and reaped the worker. With the change, the wait after Quit ranged from
2.33 to 4.05 seconds (median 2.53 seconds). These measurements cover a
synthetic damaged workbook on one Office build. Downstream VAL-02 remains
open pending qualification with the original case on a released wheel.

The failed-open stress command above repeats the operation ten times in a
single parent interpreter, using a fresh worker and owned Excel instance for
each trial. It logs the result before checking the open error, dialog count,
worker reaping and graceful Excel exit. The first failed trial fails the test.

## v1.0.0 validation record

The integrated v1 refactor completed with:

- 257 passing tests in the complete suite;
- four passing live `Project` API tests;
- a build-isolated wheel imported from a clean consumer environment;
- representative downstream live lint with zero errors, zero cross-module
  public-symbol false positives, and
  zero compile findings across 1,069 reported issues;
- zero residual Excel and worker processes.

Re-run these gates for the release commit; do not treat this historical record
as evidence for a later checkout.

## v1.1.0 validation record

The `v1.1.0` release completed with:

- 293 passing offline tests with 68.15% coverage, plus clean Ruff and mypy
  gates;
- 323 passing tests in the complete suite, including 50 sequential
  `Project.run()` operations and 25 sequential one-session workflows;
- representative downstream live lint and compile with zero errors and zero dialogs across
  1,078 reported issues;
- a build-isolated wheel installed and exercised from a clean consumer
  environment; and
- zero residual Excel or xlvbatools worker processes after live validation.

## v1.2.0 release validation record

The `v1.2.0` release completed with:

- clean Ruff, CI-scoped mypy, documentation/template parity, and diff checks;
- 350 passing fast offline tests in 7.51 seconds with 68.91% coverage;
- the build-isolated wheel contract passing in a fresh consumer environment in
  25.46 seconds;
- four live Excel smoke tests passing in 38.84 seconds and 27 single-pass Excel
  acceptance tests passing in 284.51 seconds;
- four explicit stress tests passing in 540.76 seconds, covering
  same-interpreter native teardown, five repeated direct sessions, 50
  sequential `Project.run()` operations, and 25 sequential one-session
  workflows with no native finalizer diagnostics;
- one explicitly supplied synthetic external workbook passing extraction,
  lint, and dependency analysis without scanning or invoking a consumer
  project;
- a sentinel `Workbook_Open` that remained unexecuted across extract, diff,
  inject, and live compile lint;
- a duplicate parameter/local declaration reported as both `DV001` static
  evidence and `CT001` Excel compile evidence;
- screenshot capture succeeding after VBA left `ScreenUpdating=False`, then
  restoring that state for the following workflow step; and
- zero residual Excel or xlvbatools worker processes after every live tier.

The 1.2.0 feature pass also live-verified that VBA case/spacing changes are
`equivalent` while raw text reports them as modified, that an analyzer failure
can be baselined and then cleared by `new_only` without hiding lifecycle
failures, and that a disposable workbook exposes two partial font spans through
`Project.inspect(include_rich_text=True)`. The tiered suite collects 383 tests:
382 upstream tests plus one opt-in external-workbook acceptance. Plain pytest
now runs only the 350 fast tests, roughly 147 times faster than the former
implicit 1,105.38-second complete command.

Post-release XL-15 investigation established that the 1.2.0 temporary no-op
macro was not conclusive whole-project compile evidence. Version 1.2.1 replaces
that probe with exact-target VBE Compile execution; therefore this historical
record must not be used as XL-15 acceptance evidence.

## v1.2.1 release validation record

The `v1.2.1` patch release completed with:

- clean Ruff, CI-scoped mypy, documentation/template parity, and diff checks;
- 353 passing fast tests in 11.71 seconds with 68.95% coverage;
- the build-isolated wheel contract passing in a fresh consumer environment in
  20.96 seconds;
- all 30 single-pass live Excel acceptance tests passing in 335.68 seconds;
- two consecutive six-operation compile stress runs, covering alternating
  valid and invalid projects with graceful cleanup and no residual owned PID;
- the WA-OCEAN production workbook passing exact-target whole-project compile
  validation with no `CT001` finding in 22.62 seconds; and
- zero Excel or xlvbatools worker processes after final validation.

## v1.2.2 release validation record

The `v1.2.2` patch release completed with:

- clean Ruff, CI-scoped mypy, documentation/template parity, and diff checks;
- 356 passing fast tests in 7.29 seconds with 69.32% coverage;
- the build-isolated wheel contract passing in a fresh consumer environment in
  14.63 seconds;
- all 30 single-pass live Excel acceptance tests passing in 279.76 seconds;
- five fresh-process undeclared-variable compile runs and three fresh-process
  duplicate-declaration runs preserving compiler evidence with graceful Excel
  cleanup;
- the six-operation alternating valid/invalid compile stress test passing in
  49.65 seconds; and
- zero Excel or xlvbatools worker processes after final validation.

## v1.2.3 release validation record

The `v1.2.3` patch release completed with:

- clean Ruff, CI-scoped mypy, documentation/template parity, and diff checks;
- 362 passing fast tests in 8.09 seconds with 68.69% coverage;
- the build-isolated wheel contract passing in a fresh consumer environment in
  15.06 seconds;
- all 30 single-pass live Excel acceptance tests passing in 251.65 seconds,
  with an explicit transcript scan finding no native pywin32, RPC, or COM
  finalizer diagnostics;
- all five stress tests passing in 537.10 seconds, covering six sequential raw
  COM cases, five rich COM/macro sessions, 50 `Project.run()` operations, six
  alternating valid/invalid compile operations, and 25 one-session workflows;
- a package-wide architecture test proving runtime source has no registry
  dependency or mutation path;
- exact-PID liveness and termination using bounded Win32 process handles rather
  than repeated `tasklist` or `taskkill` subprocesses; and
- zero Excel or xlvbatools worker processes after final live and stress
  validation.

This is upstream release evidence only. Re-run each consumer repository's
domain-specific screenshot and broken-startup acceptance cases after installing
the released wheel. Those cases remain owned by the consumer project.

## v1.2.4 source validation record

The merged XL-18 runtime and v1.2.4 metadata completed with:

- 367 passing offline tests in 10.29 seconds with 69.23% coverage;
- clean Ruff, CI-scoped mypy (18 source files), and dependency checks;
- 395 passing tests in the complete upstream suite in 865.44 seconds,
  including distribution, native Excel, and all five stress cases;
- no native COM finalizer signatures in the complete-suite transcript; and
- 15 passing documentation and repository-hygiene checks after integration of
  the retained validation evidence and its narrow log-file ignore exception.

The unchanged XL-18 runtime also passed three complete downstream Excel
profiles (41 tests each) and two downstream release profiles (289 tests each).
Their independent cleanup audit verified 130 public operations with graceful
shutdown, no forced termination, and no residual owned process. These runs
overlapped other PID-isolated testing on the same host; they are not
exclusive-host timing measurements. See [XL-18 qualification](xl18-shutdown.md)
for the exact candidate, environment, exclusions, and retained evidence.

Candidate qualification does not replace adoption checks against the published
wheel. Exact-artifact installation and production-workbook compile results are
reported in the GitHub release notes; downstream projects must pin and validate
that artifact rather than treating the candidate's version metadata as a release.

## v1.5.4 validation record

The `v1.5.4` release completed with:

- clean Ruff (`ruff check src tests scripts`), full-package `mypy src/xlvbatools`
  (59 source files, zero issues), documentation/template parity, and repository
  hygiene checks;
- 501 passing offline tests with 71.60% coverage;
- batched single-process disposable fixture generation building all 11 workbook
  templates in 11.6 seconds;
- all 32 live Excel acceptance tests passing in 187.3 seconds across 3 parallel
  lanes (`desktop_ui` serial screenshot lane plus 2 headless lanes, down from
  the 537-second serial baseline) with zero native COM finalizer diagnostics;
- 10 of 10 VAL-02 failed-open shutdown trials exiting gracefully in 70.4 seconds
  with zero forced terminations;
- all 6 lifecycle stress tests passing in 128.3 seconds under `--profile release
  --workers 3` (down from the 960-second serial baseline); and
- zero residual Excel or xlvbatools worker processes after live validation.

## v1.5.6 validation record

The `v1.5.6` patch release fixes parallel Excel forced terminations reproduced
under concurrent shared-workbook workflows (`RPC_E_CALL_REJECTED` during
teardown and write-lock contention on `save=False` sessions):

- clean Ruff, full-package `mypy src/xlvbatools` (59 source files, zero
  issues), documentation/template parity, and 505 passing offline tests
  (71.68% coverage);
- 4-worker shared-workbook parallel screenshot workflow stress: dropped from
  6/20 forced terminations (`20.03s` max exit wait) on `v1.5.5` to **0/40
  forced terminations** (`5.34s` max exit wait, `2.82s` median) across 40
  consecutive parallel runs;
- 4-worker mixed concurrent stress (`save=True` workflows, shared `Project.run`,
  modal `MsgBox`, VAL-02 corrupt-file open rejections, and `ScreenUpdating=False`
  screenshots): **20/20 passed**, 0 forced terminations (`6.28s` max exit wait);
- all 32 live Excel acceptance tests passing in parallel (`--workers 3`) with
  zero forced terminations and zero native COM finalizer diagnostics.

## v1.5.7 validation record

The `v1.5.7` patch release coordinates concurrent `Application.Quit` ->
process-exit teardown across parallel workers on the same Windows logon session
(`ShutdownGate`) to eliminate shared per-user Office telemetry (`MsoAria.dll` /
`OTele\excel.exe.db`) shutdown contention, hardens worker temp-directory
cleanup against transient file locks, and adds failure-triggered (and opt-in
`XLVBA_SHUTDOWN_DIAGNOSTICS=1`) PID-scoped shutdown diagnostics:

- clean Ruff (`ruff check src tests scripts`), full-package
  `mypy src/xlvbatools` (60 source files, zero issues), documentation/template
  parity, and 517 passing offline tests (71.20% coverage);
- PEP 517 build-isolated distribution contract test passing in a clean consumer
  environment;
- all 36 live Excel acceptance tests passing in parallel (`--workers 3`,
  243.2 seconds) and all 7 lifecycle stress tests passing in parallel
  (`--profile release --workers 3`, 166.0 seconds) with zero forced
  terminations and zero native COM finalizer diagnostics, including new
  regressions for concurrent identical-basename copies, unique basenames,
  shared read-only workbooks, mixed saving/failing/compile-modal sessions
  alongside an untouched unrelated Excel instance, opt-in diagnostics, and
  simultaneous-`Quit` barrier waves;
- controlled 3-worker simultaneous-`Quit` barrier A/B comparison dropping
  teardown contention spikes (`> 3.5s`) from 11/12 unserialized waves
  (`4.71–5.86s` max) to 0/18 serialized exits (`2.495s` median, `2.850s` max);
- downstream 3-worker parallel qualification against the packaged candidate
  wheel passing 131/131 audited workflows across 20 consecutive 3-worker
  focused rounds (60 ops, `2.520s` median, `2.830s` max), serial control
  (3 ops), and two complete engineering qualification runs (38/38 tests each,
  34 ops each) with zero forced terminations and zero surviving owned PIDs.
  An earlier candidate wheel before the 4-second gate hold cap observed one
  isolated Office-internal `WaitForMultipleObjectsEx` stall (`20.004s`, zero
  leaked Python COM interfaces, `XLMAIN` already destroyed) while
  `ShutdownGate` prevented any cascade to sibling workers.

## v1.5.8 validation record

The `v1.5.8` patch release eliminates intermittent `MsoUninit` forced
terminations on rejected-open and ultra-short Excel sessions by settling past
Office's deferred post-startup background initialization bursts (measured from
`DispatchEx` completion, before `ShutdownGate` and `Application.Quit`, with
`0.0s` overhead on normal workflows), omits invalid `#N/A` (`-2146826246`)
`Application.Calculation` probes when `Workbooks.Count == 0`, and adds full
phase timings, `ShutdownGate` hold-time tracking, and mid-wait vs.
pre-terminate process snapshot deltas:

- clean Ruff (`ruff check src tests scripts`), full-package
  `mypy src/xlvbatools` (60 source files, zero issues), documentation/template
  parity, and 524 passing offline tests (71.56% coverage);
- PEP 517 build-isolated distribution contract test passing in a clean consumer
  environment;
- all 40 live Excel acceptance tests passing in parallel (`--workers 3`,
  394.4 seconds) and all 8 lifecycle stress tests passing in parallel
  (`--profile release --workers 3`, 302.0 seconds) with zero forced
  terminations and zero native COM finalizer diagnostics, including the new
  rejected-open regression matrix in `tests/test_rejected_open_shutdown.py`;
- 200/200 graceful exits (zero forced terminations, zero surviving owned PIDs,
  zero unexpected dialogs) in dedicated upstream rejected-open stress
  qualification: 50 consecutive isolated default (`2.409s` median, `2.474s`
  max exit wait), 50 consecutive isolated verbose (`2.405s` median, `3.012s`
  max), 20 three-worker parallel rounds (60 ops, `2.376s` median, `3.234s`
  max), and 10 four-worker mixed valid + rejected rounds (40 ops, `2.535s` /
  `2.323s` median, `3.422s` max);
- downstream consumer qualification against the packaged candidate wheel in an
  isolated environment passing 202/202 audited Excel operations with zero
  forced terminations and zero surviving owned PIDs across the full release
  suite (45 ops, `2.569s` median exit wait), 38/38 engineering qualification
  (34 ops, `2.643s` median), 20 consecutive 3-worker focused rounds (60 ops,
  `0.000s` median settle wait, `2.540s` median exit wait, `4.368s` median
  shutdown), live compile + 40/40 VBA source equivalence + screenshot capture
  (3 ops), and 60 damaged-workbook reproducer runs (30 default `2.377s` median
  + 30 verbose `2.375s` median vs. 18/30 = 60.0% forced terminations on
  published `1.5.7`).

## v1.5.9 validation record

The `v1.5.9` patch release resolves the remaining multi-poll `MsoUninit`
deadlock observed when a late Office startup wave paused for a single `250ms`
zero-CPU interval before resuming (`mso20win32client.dll` + `mso30win32client.dll`
/ `mso98win32client.dll` infinite waits persisting even after Python worker
process exit). It upgrades startup settling to burst-aware continuous-quiet +
thread-count stability monitoring (`1.5s` continuous quiet after any detected
burst, monitoring started `1.5s` before the floor for zero extra latency on
quiet sessions) and adds full sample histories, unambiguous process vs.
post-dispatch timing origins, Office module versions, thread-ID and stack
deltas, and diagnostic thread-perturbation checks:

- clean Ruff (`ruff check src tests scripts`), full-package
  `mypy src/xlvbatools` (60 source files, zero issues), documentation/template
  parity, and 525 passing offline tests;
- PEP 517 build-isolated distribution contract test passing in a clean consumer
  environment;
- all 41 live Excel acceptance tests passing in parallel (`--workers 3`,
  439.5 seconds, including the targeted mid-burst `min_age=4.6s` regression)
  and all 8 lifecycle stress tests passing in parallel (`--profile release
  --workers 3`, 337.9 seconds) with zero forced terminations and zero native
  COM finalizer diagnostics;
- 220/220 graceful exits (zero forced terminations, zero surviving owned PIDs,
  zero unexpected dialogs) in packaged-wheel stress qualification: 50 isolated
  default (`2.416s` median exit wait), 50 isolated verbose (`2.436s` median,
  `2.500s` max, 9 natural late bursts caught cleanly), 20 targeted mid-burst
  runs at `min_age=4.6s` (20/20 active Wave 3 bursts caught cleanly, `2.432s`
  median, `2.821s` max), 20 three-worker parallel rounds (60 ops, `2.445s`
  median), and 10 four-worker mixed valid + rejected rounds (40 ops);
- downstream consumer qualification against the packaged candidate wheel in an
  isolated environment passing 202/202 audited Excel operations with zero
  forced terminations and zero surviving owned PIDs across the full release
  suite (45 ops), 38/38 engineering qualification (34 ops), 20 consecutive
  3-worker focused rounds (60 ops, `0.000s` median/max settle overhead,
  `2.660s` median exit wait), live compile + 40/40 VBA source diff +
  screenshot capture (3 ops), and 60 damaged-workbook reproducer runs (30
  default `2.456s` median + 30 verbose `2.496s` median, 16 natural bursts
  caught and settled cleanly with `0` forced terminations).
