# Changelog

All notable changes are documented here. This project follows
[Semantic Versioning](https://semver.org/) and the
[Keep a Changelog](https://keepachangelog.com/) format.

## [Unreleased]

## [1.6.1] - 2026-12-21

### Fixed

- After closing a workbook that ran a macro, xlvbatools now checks Excel
  for background activity even in long sessions. This includes macros
  that raised an error. The check detects thread replacements that leave
  the total count unchanged. If Excel becomes busy again while waiting for
  another worker to quit, xlvbatools checks for quiet again within the
  original deadline. This also covers rejected workbook opens and short
  sessions. Operation and shutdown timeouts are unchanged.

## [1.6.0] - 2026-12-21

### Fixed

- Native worksheet capture now checks the reference grid on both axes.
  It targets the reference workbook's own window and requests up to two
  repaints if Excel still shows a fill from the previous sheet.
- Cropped screenshots refresh the scroll position before capture. If the
  source heading still shows a previous zoom, an exact match against the
  same-size reference heading can locate the grid without rescaling pixels.
  Capture temporarily disables animations in the owned Excel instance and
  restores the prior setting even when rendering fails.

### Changed

- Packaged agent guidance now uses self-contained skills for setup, source
  review, VBA synchronization, workbook inspection, Excel workflows and
  troubleshooting. Python and VBA conventions live in the toolchain skill.
- `xlvba agents` keeps the existing task keys and their `_skill` aliases.
  Both point to the same procedures. The Python API, result schema, workflow
  schema, lint baseline and worker protocol are unchanged.
- `xlvba init --agents` and `xlvba agents install` validate the declared
  bundle before copying files. They ignore stale build extras and reject
  redirected files and legacy rules or workflows destinations.

### Upgrading

Installing the wheel leaves project guidance in place. Stage the new bundle
in an empty directory, merge local customizations and check the paths from
`xlvba agents` before retiring old workflows. See the
[migration guide](docs/agent-integration.md).

## [1.5.9] - 2026-12-08

### Fixed

- Upgrade startup settling in `ExcelSession._settle_startup_before_quit()` from
  a single `250ms` quiet sample to burst-aware continuous-quiet + thread-count
  stability monitoring, eliminating the remaining intermittent `MsoUninit`
  deadlock when a late Office startup wave pauses briefly for one `250ms`
  interval before resuming:
  - Monitoring starts `1.5s` before `min_age` (zero extra latency on
    already-quiet sessions) and checks both CPU delta (`<= 30ms`) and
    thread-count stability (`thread_count_delta == 0`).
  - Quiet runs require `2` consecutive quiet intervals (`0.50s`); any detected
    CPU burst or thread-count transition resets the streak and requires `6`
    consecutive quiet intervals (`1.50s` continuous quiet) up to a bounded
    `5.0s` burst-tail cap.
  - Normal sessions that opened a workbook and already exceed `5.5s`
    post-dispatch still incur `0.0s` overhead.

### Added

- Extend shutdown diagnostics with complete per-interval `startup_settle["samples"]`
  history, unambiguous dual time-origin metrics (`process_age_at_quit_seconds`,
  `post_dispatch_age_at_quit_seconds`, `post_open_age_at_quit_seconds`,
  `quiet_to_quit_seconds`, `seconds_since_last_burst_at_quit`, and
  `time_origin: "post_dispatch"` while retaining `excel_age_at_quit_seconds`),
  `sentinel` lifecycle timestamps, `office_module_versions` (`EXCEL.EXE` and
  loaded Office DLL file versions on verbose/failure paths), 4-thread blocked
  stack capture, `mid_wait` WCT + stack capture on stalled processes (`>= 8s`),
  `appeared_tids`/`disappeared_tids`, `main_thread_stack_unchanged` and
  `blocked_thread_stack_changes` in `process_snapshot_delta`, and
  `diagnostic_thread_perturbation` confirming whether diagnostic collection
  altered the target process's thread count.
- Add deterministic unit simulations of deceptive `250ms` mid-burst lulls,
  thread-count transitions, and burst-tail timeouts plus a live targeted
  mid-burst regression (`min_age=4.6s`) in
  `tests/test_rejected_open_shutdown.py`.

## [1.5.8] - 2026-12-08

### Fixed

- Settle short-lived Excel sessions before acquiring `ShutdownGate` and calling
  `Application.Quit` so teardown does not collide with Office's deferred
  post-startup background initialization bursts (`mso20win32client.dll` /
  `mso30win32client.dll` stalls inside `MsoUninit`). The settle window is
  measured from `DispatchEx` completion (`_excel_ready_monotonic`) so slow
  process spawns under CPU contention do not consume the settle budget:
  rejected/no-workbook opens settle to a `6.8s` post-startup floor (tunable via
  `XLVBA_REJECTED_OPEN_MIN_AGE`, `0` disables) plus a bounded `3.0s`
  CPU-burst-tail quiet check (`delta_cpu <= 30ms` over `250ms`), while normal
  sessions that already exceed `5.5s` post-startup incur `0.0s` overhead.
- Skip reading `Application.Calculation` in `_capture_pre_teardown_state()`
  when `Workbooks.Count == 0` (and filter `CVErr(2042)` / `#N/A`,
  `-2146826246`), removing the spurious `calculation` error value on rejected
  opens.

### Added

- Record `excel_startup_seconds`, `workbook_open_seconds`,
  `init_delay_seconds`, `startup_settle_seconds`, `excel_age_at_quit_seconds`,
  `shutdown_gate_hold_seconds`, `open_failed`, `startup_settle`, and
  `process_snapshot_delta` (mid-wait vs. pre-terminate CPU, thread, and window
  deltas) in shutdown diagnostics, and expand pre-termination blocked non-main
  thread stack capture from 2 to 3 threads.
- Add unit, live native Excel regression matrix (damaged plain-text, empty,
  truncated, invalid-ZIP, missing, repeated, valid/invalid transitions,
  3-worker concurrent with unrelated live Excel isolation, and 4-worker mixed
  valid + rejected load), and stress tests in
  `tests/test_rejected_open_shutdown.py`.

## [1.5.7] - 2026-12-08

### Fixed

- Coordinate concurrent `Application.Quit` -> process-exit teardown across
  parallel workers in the same Windows logon session using a bounded,
  STA-pumping per-user Win32 named mutex (`ShutdownGate`,
  `Local\xlvbatools-excel-shutdown-v1`, opt-out via
  `XLVBA_SHUTDOWN_SERIALIZE=0`). Only the short post-close `Quit` -> exit
  window is serialized (with a 4-second hold cap so a stalled instance never
  head-of-line blocks sibling workers), eliminating concurrent `MsoAria.dll` /
  per-user Office telemetry SQLite contention while keeping workbook opens,
  macros, saves, and closes parallel.
- Clear `Application.CutCopyMode = False` and mark non-saving workbooks
  `Saved = True` defensively before `Workbook.Close(False)`, and explicitly
  clear local COM proxies in `set_named_range` / `get_named_range`.
- Pass `ignore_cleanup_errors=True` to the worker's `TemporaryDirectory` so a
  transient antivirus or external file-scanner handle on `progress.json` during
  temp cleanup cannot discard a completed operation's result.

### Added

- Add lightweight failure-triggered (and opt-in via
  `XLVBA_SHUTDOWN_DIAGNOSTICS=1`) PID-scoped shutdown diagnostics in
  `cleanup.details["shutdown_diagnostics"]` covering `xlvbatools` provenance,
  request/worker/Excel PIDs and Win32 creation timestamps (guarding against PID
  reuse), per-phase timings, COM-busy retry and HRESULT history, primitive
  pre-teardown Excel state, `pythoncom` interface/gateway counts, owned visible
  and hidden top-level windows, Wait Chain Traversal thread state, and bounded
  x64 stack traces for the main thread and top blocked background threads right
  before forced termination. Zero COM proxies are retained.
- Add parallel shutdown unit, live Excel, and barrier stress regressions in
  `tests/test_parallel_shutdown.py`.

## [1.5.6] - 2026-12-07

### Fixed

- Open non-saving `Project.workflow(..., save=False)`, `Project.run(...,
  save=False)`, and standalone read-only inspection/VBA sessions with
  `ReadOnly=True`, and pass `Notify=False` to every `Workbooks.Open` call so
  parallel workers reading the same workbook never contend on `~$` write locks
  or async file-availability notifications.
- Retry transient COM-busy errors (`RPC_E_CALL_REJECTED` and
  `RPC_E_SERVERCALL_RETRYLATER`) within a bounded window during Excel teardown
  (sentinel setup, `Workbook.Close`, and `Application.Quit`) while pumping STA
  messages and releasing dispatch frames, preventing forced terminations after
  completed workflows.
- Restore immediate post-`Workbooks.Open` `init_delay` settling so Excel's main
  STA thread drains Office background startup callbacks before VBA/COM calls
  start.
- Extend PID-scoped `DialogWatchdog` modal detection to cover Excel SDM
  (`bosa_sdm_XL*`) and Office `NUIDialog` dialogs in addition to `#32770`.

## [1.5.5] - 2026-12-05

### Fixed

- Recognize procedure calls after a colon-separated VBA declaration. The call
  graph now includes those calls, so lint rule `DC003` no longer reports the
  called private procedure as unused.

## [1.5.4] - 2026-12-05

### Added

- Add `scripts/qualify.py` to run clean-checkout builds, static gates,
  concurrent Python packaging checks, and parallel live Excel verification in
  one command with structured timing output.
- Add `--workers`, `--profile {soak,release}`, `--fixture-dir`, `--wheel-path`,
  `--skip-distribution`, and the `excel-all` suite to `scripts/test.py`,
  isolating desktop-UI screenshot tests into one serial lane alongside
  load-balanced headless Excel lanes with native crash-signature scanning.
- Support batched single-process template generation (`--batch-dir`) in the
  test workbook factory and `--xlvba-fixture-dir` / `--wheel-path` /
  `--stress-profile` options in pytest.
- Expand `mypy` coverage to the full `src/xlvbatools` package in CI and
  configuration.

### Changed

- Use `MsgWaitForMultipleObjects` on an exact-PID process handle during
  graceful Excel teardown and event-driven `process.wait()` in the worker
  parent, removing fixed polling latency without altering cleanup contracts.
- Overlap Excel's post-`Workbooks.Open` settle budget with real session work on
  successful opens while preserving the full settle interval before `Quit` on
  instant-exit and rejected-open (VAL-02) paths.
- Eliminate redundant `PrintWindow`/window-prep passes and disk PNG round-trips
  during native screenshot capture, reducing paint dwell from 200 ms to 60 ms.
- Modularize shared VBA built-in symbols (`analysis/_builtins.py`) and
  Markdown workbook rendering (`workbook/_markdown.py`).

### Fixed

- Remove stale component files from managed VBA folders during full
  `extract_all`, while preserving unrelated root files.
- Validate `Attribute VB_Name` before removing an existing workbook component
  during injection, disable `save_on_exit` on standalone injection or cell
  modification failures, support ActiveX `.dsx` resources safely, and reject
  path traversal in manifests and component paths.
- Capture all visible `#32770` dialogs owned by the target Excel PID
  (including custom `MsgBox` titles and localized Office dialogs), use
  monotonic deadlines, and early-exit VBE compile polling once finished.
- Temporarily unhide and restore hidden worksheets when
  `include_hidden_sheets=True` is explicitly requested, sanitize Windows-illegal
  screenshot filenames, validate GDI handles in native capture, and propagate
  workbook close errors and underlying workflow step error types.
- Fix VBA token diff normalization (`#If` comments, `#1` file channels,
  numbers, and two-character operators), zero-argument expression call
  detection and `Property Get`/`Let` visibility in call graphs, `Static` /
  multiline `If` / colon-statement formatting, lint rule false positives and
  case-insensitive `disabled_rules`, line-stable `DV001`/`DP001` baseline
  fingerprints, and snapshot zip-slip/symlink/prune/hash-delimiter edge cases.
- Fix CLI option inheritance (`xlvba agents --text install`), TOML escaping and
  unknown-key rejection in configuration loading, string-token preservation
  (`"007"`, `"2026_01"`) in `xlvba modify`, `xlvba dump --write-json` implying
  data collection, and JSON exit-code-2 envelopes for `xlvba snapshot`.
- Fix `publish_tree` relative/8.3 path handling on Windows, rotating log
  handler teardown and `log_name` validation, `PlatformError` inheritance from
  `XlvbaError`, and malformed `direct_url.json` handling in `version.py`.

## [1.5.3] - 2026-12-04

### Changed

- Allow Excel its configured initialization interval after it rejects a workbook.
  This gives Office background services time to settle before the worker requests
  shutdown. The default interval adds 1.5 seconds to the rejected-open path.

## [1.5.2] - 2026-12-04

### Changed

- Declare Python 3.15 support and include it in offline CI, dependency audits,
  wheel installation tests, and the Windows Excel acceptance workflow.

## [1.5.1] - 2026-12-04

### Fixed

- Release completed pywin32 dispatch frames during exceptional shutdown. On
  Windows the isolated worker runs Excel in a session-owned COM apartment so
  it can release that apartment before waiting for Excel to exit.
- Quit Excel directly after a failed workbook open and preserve the original
  Excel error code in macro diagnostics.
- Report Excel's Quit call duration, process exit wait, and total teardown
  time in cleanup diagnostics. Macro attempt durations include startup and
  shutdown, and the macro execution duration is available separately.
- Retain late dialog events in macro diagnostics and report save or close
  exceptions even when their message is empty.

## [1.5.0] - 2026-11-30

### Fixed

- Lint distinguishes mismatched procedure terminators, tracks class member types
  and error modes per procedure, and recognizes explicit object assignments
  and `For Each` variables. Quoted strings and comments no longer trigger
  headless UI or active-object checks. Duplicate public names in separate
  standard modules produce a warning because module-qualified calls compile.

- Preserve the workbook and VBA source when restore encounters a damaged
  archive, a locked workbook, or a target at the rolling retention limit.
  Serialize snapshot operations across threads and preserve manual checkpoints
  when rotating injection backups.
- Stage component exports before publication, retain binary UserForm resources,
  and report missing component files and lossy encoding attempts as failures.
- Keep executable VBA `End` statements in comparisons and correctly indent
  nested blocks and consecutive procedures. Reuse the loaded module source
  for file and workbook call analysis.
- Read the worker's final ownership record on abrupt exit. Preserve startup
  cleanup evidence and reject nonfinite timeouts before dispatch.
- Preserve Excel dates and currency in inspection JSON and report the scope
  of named ranges from the owning name. Improve configuration, search, and
  modification errors and ignore Excel owner files during initialization.
- Return VBA Function results in the macro details and retain COM errors in
  diagnostics. Reconfiguring CLI logging closes its previous file handler and
  preserves the host application's root logger.

## [1.4.1] - 2026-11-01

### Fixed

- Release exception traceback references before quitting Excel when shutdown
  preparation, workbook saving, or workbook closing fails. Preserve error text
  in cleanup diagnostics without retaining the COM proxies in those frames.
  Report shutdown-workbook preparation errors in the log as well as diagnostics.

## [1.4.0] - 2026-10-31

### Added

- Add screenshot gridline modes `native`, `forced`, `off`, and `custom` to
  `Project.inspect`, `InspectStep`, workflow JSON, and `xlvba dump --gridlines`.
  `GridlineOptions` configures custom hex color, opacity, pixel width, and
  solid/dashed/dotted lines. Screenshot headings can be disabled independently.
- Capture real Excel heading boxes, fonts, and worksheet pixels at native DPI
  and zoom. Measure grid positions from a geometry reference and compose
  unscaled tiles. Default overlay color/width follow Excel's actual UI, and
  explicitly formatted borders retain priority over added gridlines.

### Changed

- Default screenshots to the workbook's native gridline visibility and
  formatting. Select `forced` to retain the former full-grid overlay, including
  lines over filled cells and merged ranges. Other modes temporarily hide
  Excel's native gridlines and restore the target worksheet view after capture.

## [1.3.1] - 2026-10-30

### Fixed

- Service pending STA messages while waiting for Excel to exit, allowing COM
  callbacks to complete within the existing cleanup deadline. Preserve the
  caller's COM apartment and quit message, and bound each message batch.
- Record a natural process exit observed at the grace deadline as graceful
  instead of returning a contradictory cleanup report. Forced termination
  remains unclean, and cleanup exceptions now include the actual state flags.

## [1.3.0] - 2026-10-30

### Security

- Require Pillow 13.0.0 or newer at runtime and setuptools 84.2.1 or newer for
  builds. Add security constraints for the development toolchain
  and its transitive dependencies.
- Add daily vulnerability audits on Windows and Linux, also run for pull
  requests and pushes to `main`, and weekly Dependabot updates for Python
  requirements and GitHub Actions. Pin workflow actions to full commit IDs.

### Changed

- Require Python 3.11 or newer because patched Pillow releases no longer
  support Python 3.10. Update the CI matrix and installation documentation.

## [1.2.4] - 2026-09-04

### Fixed

- Require a signaled process handle before certifying owned-process exit.
  Windows can expose an exit code before process termination is complete;
  unknown wait results remain unclean instead of accepting premature cleanup.

- Request `Application.Quit()` after releasing child and application-wrapper
  COM proxies, retaining only the raw dispatch interface for the final call.
  This prevents native type-info finalizer errors after Excel disconnects.
  The previous sentinel path posted window/thread messages during owned Excel cleanup
  without calling Quit, intermittently leaving the automation server alive
  after successful downstream workflows (WA-OCEAN XL-18). Preserve the
  PID-scoped watchdog, cleanup deadline, and strict forced-termination failure.

### Changed

- Reclassified the complete test suite by Lowest Feasible Layer, removed eight
  redundant live Excel executions, consolidated repeated unit permutations,
  and added a stale-test-import gate.
- Pull requests now run a three-case minimal-workbook Excel smoke suite; full
  Excel acceptance runs nightly or on manual dispatch, with stress remaining
  an explicit manual reliability gate.
- Feature-branch pushes no longer duplicate the complete offline workflow that
  the pull-request event already runs; direct `main` pushes remain covered.
- Automatic native Excel checks require the explicit
  `XLVBA_EXCEL_CI_ENABLED=true` repository variable, preventing PRs from
  waiting indefinitely when no matching self-hosted runner is registered.

## [1.2.3] - 2026-07-20

### Added

- Public `InspectionOutput.screenshot_diagnostics` records the selected native
  picture format, bounded COM attempts, clipboard image formats before and
  after each attempt, active workbook/sheet/range and viewport state, off-screen
  window bounds, and native image-validation metrics.

### Fixed

- XL-17: headless worksheet screenshots now scroll the requested range into the
  active viewport, request Excel's vector picture format before falling back to
  bitmap, and use a bounded format-aware retry matrix instead of repeatedly
  invoking the same failing `Range.CopyPicture` call.
- Exhausted native capture failures now retain structured evidence as
  `screenshot_capture_failed` in phase `screenshot_capture`, including through
  one-session workflows, while preserving fail-closed rendering, invisible
  owned Excel, and the post-`session_start` no-replay boundary.
- Excel startup and teardown no longer read or modify COM add-in registry
  configuration. Teardown instead releases all COM proxies while a disposable
  sentinel workbook keeps the owned instance alive, then requests normal
  shutdown through the exact PID-verified Excel window after every proxy has
  been released in a safe order.
- Exact-PID liveness checks and forced-cleanup fallback now use bounded Win32
  process handles instead of spawning repeated `tasklist` and `taskkill`
  subprocesses during sustained Excel workloads.
- `CleanupReport.details` now merges explicit structured cleanup evidence with
  unknown additive fields instead of nesting an existing `details` mapping.

## [1.2.2] - 2026-07-20

### Fixed

- XL-16: compiler dialogs are now considered dismissed only after their Win32
  window is confirmed hidden or destroyed. Busy VBE dialogs receive a bounded
  queued-click fallback, reused dialog handles remain eligible for dismissal,
  and the PID-scoped watchdog stays active through the complete graceful-exit
  window. Canonical invalid-workbook lint therefore preserves compiler
  evidence while requiring clean Excel shutdown instead of exact-PID force
  termination.

## [1.2.1] - 2026-07-20

### Fixed

- XL-15: live lint now invokes the VBE's actual whole-project Compile command
  as the typed command-bar button (`Type=1`, `ID=578`) instead of treating a
  temporary no-op macro as compile proof. The operation activates and verifies
  the requested workbook's exact VBProject, keeps the VBE hidden, preserves
  module/line/dialog evidence for real failures, and fails closed when the
  compile state remains ambiguous.
- VBE and dialog-watchdog COM references are released without nested proxy
  leaks, and dialog protection now remains active through workbook close and
  Excel quit so valid and invalid compile operations shut down cleanly.

## [1.2.0] - 2026-07-19

### Added

- `DV001` static analysis for case-insensitive duplicate parameter, local,
  constant, and module declarations that prevent VBA compilation.
- Native screenshot content metrics and structured
  `render_content_mismatch` diagnostics when populated workbook ranges
  repeatedly produce implausibly blank bitmaps.
- VBA-token-aware workbook/source comparison, with case- and spacing-only code
  differences reported as `equivalent` while string and comment text remain
  exact. Raw text comparison remains available explicitly.
- Opt-in, bounded partial rich-text font runs in worksheet cell dumps and
  one-session inspection steps.
- Repeatable lint severity and rule selection, versioned line-stable baselines,
  atomic baseline creation, and multiset-aware new-finding output for both
  source and live-workbook analysis.

### Changed

- The default pytest command is now a fast offline gate. Live Excel,
  sequential stress, distribution, and explicitly supplied downstream
  workbooks have separate enforced tiers and a seekable-output test runner.
- Live test workbooks are synthetic, built in an isolated child process, and
  copied per test; the library suite no longer scans local workbook folders or
  depends on a consumer project.
- Multiple snapshots created in one second receive deterministic numeric
  suffixes instead of blocking until the wall clock advances.
- Repository ignore rules now cover generated Python, packaging, test, Excel,
  snapshot, log, crash, and local-secret state while preserving reviewed test
  fixtures and both maintained agent-guidance trees.
- Extraction, injection, differencing, inspection, modification, component
  listing, and live lint now suppress workbook events before `Workbooks.Open`.
  Non-executing operations also force-disable macros; live compile enables only
  its explicit post-open probe while events remain suppressed.
- Noninteractive sessions continuously hide the owned VBE main window. The VBE
  may remain visible only in the explicit interactive debugger.
- Live compile tests fail closed when VBE compilation cannot be verified.
- Screenshot capture forces a repaint in the owned Excel process, retries the
  complete copy/export transaction, validates native pixels before adding
  headers or gridlines, and restores the caller's visibility and
  `ScreenUpdating` state.
- `Project.diff()` and `xlvba diff` now use VBA-aware comparison by default;
  use `comparison="text"` or `--comparison text` for raw line differencing.
- The additive result schema is `1.3`, the private worker protocol is `2.2`,
  and the lint-baseline schema is independently versioned at `1.0`.
- Version diagnostics distinguish the authoritative imported-code version from
  potentially stale editable-install metadata and flag any mismatch directly.

## [1.1.0] - 2026-07-18

### Added

- Typed, versioned one-session workflows through `Project.workflow()` and
  `xlvba workflow`, with ordered macro, range-write, and inspection steps,
  fail-fast results, explicit save-on-success, durable step progress, and one
  overall timeout.
- Typed `AttemptDiagnostic` and `WorkerExitReport` evidence for every isolated
  executor attempt, including the retry reason and explicit worker reaping.
- Repeatable typed `xlvba run --named-range NAME=VALUE` inputs, explicit
  `--save`/`--no-save` behavior, and opt-in isolated Excel visibility through
  `--visible`.
- A copy-ready PowerShell and Python getting-started guide, plus a packaged
  agent onboarding workflow covering installation, configuration, common
  flags, public imports, result handling, and cleanup checks.
- Versioned machine-readable command discovery through `xlvba help [command]`,
  including parser-derived flags, defaults, choices, and nested subcommands,
  plus complete conventional help with examples for every public command.
- Incremental packaged agent-guidance installation for existing repositories
  through `xlvba agents install`, with explicit scoped overwrite support.
- Immutable operation-specific output models and a typed public snapshot
  service with structured snapshot metadata and errors.
- Automated Ruff, mypy, offline coverage, wheel, and manual Excel lifecycle
  validation workflows.

### Changed

- `IsolatedExecutor` now owns a single shared two-attempt ceiling and one
  overall timeout budget. It automatically retries only a proven failure to
  create a worker or a cleanly reaped worker exit before `session_start`;
  post-ownership, timeout, dialog, protocol, VBA, and ambiguous-cleanup
  failures are never replayed.
- Worker progress now publishes `session_start` durably before any session
  construction, and worker-process exit evidence is separate from Excel
  cleanup evidence.
- The additive result schema is `1.2`, the private worker protocol is `2.1`,
  and the new workflow request schema is independently versioned at `1.0`.
- Agent templates are self-contained for downstream repositories and now
  distinguish package installation, `.agents/` installation, and project
  configuration. Documentation now indexes every guide and names every public
  export explicitly.
- The current reliability contract is documented at
  `docs/headless-reliability.md` rather than under a migration-era filename.
- CLI commands now emit one versioned JSON result envelope to stdout by
  default. Text and table presentations require `--text`, `--table`, or the
  corresponding explicit `--output-format` value.
- Graph payload representation is selected independently with
  `--graph-format`; dump file creation is explicit through `--write-json` and
  `--write-markdown`.
- Operation arguments are recursively immutable and only the idempotent
  modification operation may request a transient retry.
- Snapshot metadata uses atomic writes and crash-safe operating-system locks.
- The CLI parser, entry point, and command implementations are separate
  modules.
- Worker failure details retain structured error, timeout, traceback, and log
  evidence in the public result envelope.
- Distribution metadata uses an SPDX license expression and ships the MIT
  license text in source and wheel artifacts.

### Removed

- The image-wide Excel termination helper and direct public exposure of the
  internal snapshot store.
- A redundant third copy of agent templates; packaged templates are now the
  canonical source mirrored by the active `.agents/` tree.

## [1.0.0] - 2026-07-14

### Added

- `Project`, the single high-level API for configured workbook automation.
- Typed `Operation`, `OperationRequest`, `OperationResult`, and `Executor`
  contracts suitable for thin downstream wrappers and dependency injection.
- One project-level VBA symbol index shared by extracted-source and live-
  workbook linting.
- Independent version identifiers for the package, serialized result schema,
  and private worker transport.
- Isolated wheel validation in a fresh consumer virtual environment.

### Changed

- Every Excel-backed `Project` and CLI operation now uses the same typed,
  isolated executor boundary.
- CLI JSON output is consistently the complete `OperationResult` envelope.
- Live-workbook lint now resolves public standard-module symbols across the
  whole VBProject before evaluating module rules.
- Worker protocol advanced to `2.0`.
- Package maturity advanced to `Production/Stable` with `1.0.0` as the first
  supported public contract.
- Documentation, active agent guidance, repository templates, and packaged
  templates now describe the same v1 API, result envelope, owned-PID safety
  rules, hidden-sheet defaults, and release workflow.

### Removed

- Legacy top-level exports including `XlvbaProject`, `ExcelSession`,
  `lint_files`, `lint_workbook`, `run_macro`, and raw workbook helpers.
- `OperationResult.from_legacy` and the legacy dictionary-conversion layer.
- Public compatibility promises for implementation subpackages. Low-level
  COM, VBA, workbook, and macro modules are private worker backends.
