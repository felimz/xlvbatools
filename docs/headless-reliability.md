# Headless reliability contract

These current invariants define xlvbatools v1. Application code receives them
through `Project`; implementation subpackages are not an alternate public API.

## Isolation and ownership

- Every Excel-backed attempt starts one directly tracked worker.
- The worker starts and reports one owned Excel PID.
- No operation attaches to an existing desktop Excel instance.
- No cleanup path terminates Excel by image name.
- On timeout, the parent targets the reported Excel PID before the exact worker.
- Raw COM proxies never cross the process boundary.
- Related steps in one workflow share one owned worker and Excel PID; separate
  workflows never share either.

## COM lifetime

- Worksheets, ranges, names, VBE components, and other child proxies are
  released while their owning session is still alive.
- A worker balances only the COM apartment initialization it performed.
- Startup never reads or modifies Excel's registry configuration. Installed
  COM add-ins load according to the user's existing Excel configuration.
- Teardown closes the target workbook, releases all COM proxies while a blank
  sentinel workbook keeps the owned instance alive, releases the application
  proxy before the sentinel proxy, and then invokes `Application.Quit` through
  the retained raw `IDispatch` interface before releasing it.
- If Excel rejects the workbook during open, teardown suppresses events and
  alerts, releases dispatch references retained by the exception, and calls
  `Application.Quit` directly. It creates a sentinel only when closing a
  target workbook.
- Teardown waits for graceful Excel/VBE exit before targeted termination.
- Graceful-exit waiting uses `MsgWaitForMultipleObjects` on the owned process
  handle while dispatching pending messages on the calling STA thread so COM
  callbacks can finish without fixed polling delays. Message batches are
  bounded, and a caller's `WM_QUIT` message is reposted with its original exit
  code. Caller-owned COM initialization is preserved.
- Excel's configured post-open initialization settle interval (`init_delay`,
  default 1.5 seconds) runs immediately after `Workbooks.Open` returns or
  raises while Excel's main STA thread is idle.
- `Workbooks.Open` always passes `Notify=False`, and non-saving macro and
  workflow runs (`save=False`) open workbooks with `ReadOnly=True` so
  concurrent workers reading the same workbook never contend on exclusive write
  locks or async file-availability notifications.
- Teardown retries transient COM-busy responses (`RPC_E_CALL_REJECTED` and
  `RPC_E_SERVERCALL_RETRYLATER`) within a bounded window while pumping STA
  messages and releasing dispatch frames before deciding whether `Quit` failed.
- Short-lived Excel sessions (most notably rejected workbook opens with no open
  workbook, or ultra-short sessions finishing under `5.5s` post-startup) settle
  past Office's deferred post-startup background initialization bursts before
  acquiring `ShutdownGate` and calling `Application.Quit`. The floor is
  measured from `DispatchEx` completion (`6.8s` default for rejected opens,
  overridable via `XLVBA_REJECTED_OPEN_MIN_AGE`).
- Sessions that call `Application.Run` also check for activity after
  `Workbook.Close`, even when the macro raised an error or the session is
  already past the startup floor. Excel can still be retiring threads while
  VBA unloads. Long sessions that did not run a macro skip this check.
  Monitoring starts after close, at most `1.5s` before the floor. A quiet
  interval uses at most `30ms` of CPU in `250ms` and has the same set of
  Excel thread IDs when available. Two consecutive quiet intervals suffice
  unless a burst or thread change occurs, in which case six are required.
  The initial check has a `5s` budget after the floor or the start of
  monitoring, whichever is later. With diagnostics enabled, inspect
  `shutdown_diagnostics.startup_settle.samples` for `thread_turnover`.
- Concurrent workers in the same Windows logon session coordinate the short
  post-close `Application.Quit` -> process-exit window through a bounded,
  STA-pumping per-user Win32 named mutex (`Local\xlvbatools-excel-shutdown-v1`,
  disable with `XLVBA_SHUTDOWN_SERIALIZE=0`). The gate is released on process
  exit or after 4 seconds, eliminating parallel `MsoAria.dll` / Office
  telemetry teardown contention without serializing workbook work or letting a
  single stalled process block siblings.
- A session can become busy again while waiting for the mutex, even after
  Excel rejects a workbook. Workers that sampled activity before the wait
  keep checking CPU and thread IDs as they pump messages.
  Renewed activity triggers another six-interval quiet check before taking
  the mutex. Each recheck uses at most `5s` of the remaining wait budget.
  See `cleanup.details.shutdown_gate.activity_rechecks` for the trigger,
  duration and outcome. The operation timeout, process exit grace period
  and strict cleanup checks are unchanged.
- Slow or unclean shutdowns (and opt-in `XLVBA_SHUTDOWN_DIAGNOSTICS=1` runs)
  attach PID-scoped Win32 diagnostics (`cleanup.details["shutdown_diagnostics"]`)
  recording process creation timestamps, per-phase timings, COM retry/HRESULT
  history, primitive pre-teardown Excel state, `pythoncom` reference counts,
  owned visible and hidden windows, Wait Chain Traversal state, and bounded x64
  stack frames before forced termination while retaining zero COM proxies.
- Worker scratch-directory cleanup tolerates transient external scanner locks
  (`ignore_cleanup_errors=True`) so a completed result is never discarded by
  temporary file removal.
- A natural exit observed at the grace deadline is retained in the cleanup
  report. The existing grace period and forced-termination rejection remain
  unchanged.
- Liveness polling and the final exact-PID fallback use Win32 process handles;
  cleanup does not spawn `tasklist` or `taskkill` commands on every poll.
- Sequential tests inspect stdout and stderr for native finalizer diagnostics;
  a zero process exit code alone is insufficient.

## Dialog safety

- Auto-dismissal starts only after Excel PID discovery and is PID-scoped.
- Cross-process window text and click operations are bounded by
  `SendMessageTimeoutW`.
- Captured events preserve multiline text and child-control diagnostics.
- A dismissal is successful only after the dialog is confirmed hidden or
  destroyed. Failed clicks are retried on a later bounded poll, including when
  VBE reuses the same window handle for a shutdown-time compiler prompt.
- The PID-scoped watchdog remains active after normal shutdown is requested
  and throughout graceful-exit polling so late VBE prompts cannot strand Excel.
- Live compile resolves the VBE Compile command specifically as an Office
  command-bar button (`Type=1`, `ID=578`). Searching by ID alone is forbidden
  because it can resolve a popup control and expose the File menu.
- The requested workbook's normalized VBProject filename must match
  `ActiveVBProject` before and after Compile; xlvbatools refuses to attribute
  another workbook or add-in's compile state to the target.
- The PID-scoped watchdog also hides the owned VBE editor frame throughout
  every noninteractive operation. Only `xlvba debug` permits it to remain
  visible.
- A disabled Compile button conclusively verifies a valid project. A captured
  compiler failure produces `CT001` with the best available dialog, module,
  line, column, and context evidence. Any other state is an unverifiable
  `CT001`; it never degrades to a warning or passing lint result.

## Deadlines and retries

The parent enforces one deadline around the complete operation, including any
retry. Python threads are not used to interrupt blocking COM calls. The
executor permits at most two total attempts.

One automatic retry is safe only before Excel ownership: child-process
creation failed before a PID existed, or the worker exited during
`worker_start`, was reaped without force, and reported no Excel PID, dialog,
timeout, or ambiguous cleanup. Every worker durably publishes `session_start`
before Excel session construction; that phase is the no-replay boundary.
Session startup, workbook, VBA, macro, protocol, dialog, timeout, and cleanup
failures are not startup-retried.

A workflow uses one deadline for all steps, saving, and cleanup. Durable
progress includes the current step ID, kind, index, count, and phase so a
parent-enforced timeout identifies the interrupted stage. A workflow is never
replayed after `session_start`, even if Excel has not yet reported its PID.

Only idempotent modification may use the same remaining attempt for a
recognized transient RPC disconnect after its owned Excel process is confirmed
stopped. Startup and modification retry policies cannot stack beyond two total
attempts. Callers do not enable or reproduce these policies themselves.

## Workbook behavior

- Source-management, lint, inspection, and modification sessions disable
  events before `Workbooks.Open`. A broken `Workbook_Open` therefore cannot run
  while xlvbatools is extracting, injecting, diffing, linting, listing,
  inspecting, or modifying a workbook. Non-executing operations force-disable
  macros; an enabled live compile test permits only its explicit post-open VBE
  Compile operation while events remain suppressed.
- Only explicit macro execution and workflow sessions opt into workbook code.
- Inspection is read-only with macros, events, and link updates disabled.
- Visible worksheets are the screenshot default.
- Hidden and VeryHidden worksheets require explicit opt-in.
- Mutating operations do not save after an operation exception.
- Strict named-range setup failures stop before macro invocation.
- Workflows stop after the first failed step, mark remaining steps `not_run`,
  and perform an explicit save only after every step succeeds.
- Screenshot rendering copies native Excel pixels with DPI-aware coordinates.
  A blank geometry reference measures exact cell edges; source VBA is not copied.
- Screenshot rendering makes only the owned Excel window renderable, forces a
  viewport scroll and range repaint, copies unscaled body and heading tiles,
  validates the body before adding optional grid overlays, and restores the
  prior view, visibility, and `ScreenUpdating` state. A
  populated range that remains implausibly blank fails with
  `render_content_mismatch`; exhausted native capture fails with
  `screenshot_capture_failed`. Both retain bounded per-attempt evidence.
- Native gridlines preserve the worksheet's view by default. Forced/custom
  overlays and off mode temporarily hide the target sheet's native gridlines,
  then restore its original setting even if capture fails. Explicit cell
  borders remain part of Excel's native bitmap.

## Acceptance

For an Excel-backed result:

```python
result.require_success()
cleanup = result.require_clean_shutdown()
assert cleanup.is_clean
```

Operation success and clean shutdown are independent conditions. The result
preserves phase, error, request timing, dialog events, worker PID, Excel PID,
cleanup fields, and per-attempt retry evidence so wrappers never need private
process inspection. `HeadlessCleanupError` also includes the cleanup flags in
its message so a short traceback distinguishes a missed quit request, forced
termination, and workbook close/save failures.

The message-pump requirement follows the Windows
[single-threaded apartment contract](https://learn.microsoft.com/en-us/windows/win32/com/single-threaded-apartments).
Regressions cover deadline-boundary exit and a real child process whose exit
depends on a callback delivered to the waiting thread's message-only window.
