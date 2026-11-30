# xlvbatools code review, November 2026

The review started from `fd39fa5` on `main` with 417 passing offline tests.
The highest-impact defects affected rollback, the trustworthiness of a clean
VBA diff, and the decision to replay work after a worker exited.

## Findings and fixes

| Area | What could go wrong | Change and regression evidence |
| --- | --- | --- |
| Snapshot restore | Creating a safety snapshot could prune the restore target. A missing archive could erase the current modules after replacing the workbook. | Stage and check both layers first. Defer retention until the restore completes. A simulated locked workbook exercises source rollback. Tests also restore legacy and empty source archives, recover a deleted workbook while saving surviving VBA edits, and exercise damaged artifacts. |
| Snapshot creation | Pruning before the metadata write could destroy the previous checkpoint on a disk error. Threads sharing a service could bypass its file lock. | Publish metadata before removing expired artifacts and make reentrancy thread-local. Tests inject a metadata-write failure and create eight checkpoints concurrently. |
| Injection backups | Single-component imports ignored the configured retention limit. Rediscovering configuration from the workbook directory could send backups to a different location. Backup rotation could delete manual checkpoints. | Send the snapshot directory and limit through the worker for both import paths. Apply the injection limit to automatic backups. |
| VBA transfer | An export error could publish an incomplete manifest. A UserForm export discarded the binary controls file, and import could replace unrepresentable characters. | Stage component files and report export failures. Carry referenced form resources through import. Encode with the Windows ANSI code page before removing the original component. The Excel acceptance case round-trips a form with a named label. |
| Comparison and formatting | The header filter matched executable lines beginning with `End`. A missing `End If` could compare equal, and indentation could carry over to the next procedure. | Parse the exported designer preamble separately. Compare actual VBA terminators in both comparison modes and process them normally in the formatter. |
| Worker lifecycle | A worker could record Excel ownership between the last parent poll and its exit. A save error containing a transient RPC message could trigger a second modification. | Read the final progress record before cleanup or retry. Restrict transient modification retry to the edit phase. Test timeout, abrupt exit, save failure, and nonfinite deadline inputs. |
| Macro and inspection results | Function return values were discarded. Dates and currency could prevent a completed inspection from serializing. Named-range scope came from the formula's target sheet. | Preserve scalar and array Function results in macro details. Serialize dates and currency consistently with JSON exports. Read scope from the defined name. |
| Lint and graph | Live lint wrote all modules to a temporary directory. Source lint repeatedly scanned the tree to locate unused procedures. Calls with arguments or duplicate procedure names could resolve incorrectly. | Analyze the loaded modules directly. Index qualified and local names and reuse component paths and line numbers in findings. |
| CLI and embedding | Initialization could select an Excel owner file. Invalid regexes could look like successful empty searches. Reconfiguring logging removed host root handlers. | Ignore owner files, report invalid patterns as CLI failures, validate configuration and ineffective edits, and close only the package's previous logging handlers. |

## Lint timing

On this Windows machine, a synthetic source tree with 40 standard modules
and 320 private procedures took **0.1996 s** to lint at the baseline commit and
**0.0618 s** with the reviewed source. Both versions produced the same 320
findings, including messages and source locations after normalizing path
separators. Each figure is the median of five timed calls after one warmup.
The comparison alternated version order, used fresh Python interpreters, and
timed `lint_files` after module import. The input emphasizes unused-procedure
analysis. Excel startup time is outside this measurement.

## Validation scope

| Check | Result during the review |
| --- | --- |
| Offline suite | 463 passed, 71.63% line coverage |
| Live Excel acceptance | 33 passed |
| Excel lifecycle stress | 5 passed, including 50 consecutive macro runs and 25 workflows |
| Wheel built and installed in a clean environment | 1 passed |
| Ruff and scoped mypy | Ruff passed for source, tests, and scripts. Mypy passed for 25 source files. |
| Package checks | `pip check` passed. `pip-audit` reported no known advisories for 70 pinned third-party packages. |

The offline suite covers the public Python API, CLI result envelopes, project
configuration, snapshot persistence, VBA analysis, and worker failure paths.
The native suite uses disposable Excel workbooks for source synchronization,
compile checks, macro execution, one-session workflows, screenshots, and
cleanup. The stress tier includes 50 public macro runs in one parent process.
The distribution tier builds with PEP 517 isolation and runs the installed CLI
outside the checkout.

This pass used Windows and Python 3.14.4 with the locally installed Excel.
Other Office builds, production workbooks, and concurrent publication of
independent exports into the same destination were outside the test matrix.
Snapshot rollback covers reported filesystem errors. A machine power loss
during a multi-file restore can still require recovery from the safety copy.
