---
name: vba-edit
description: "Reconcile an exported VBA tree with its workbook, preview an injection and verify the saved project."
---

# Decide which copy should change

For native operations, apply the [workbook safeguards](../../AGENTS.md) and check [Excel and worker exit](../xlvba-toolchain/SKILL.md).

Resolve `xlvbatools.toml` and inspect existing source edits, untracked files
and workbook changes. The examples assume the configured workbook and
`vba_source` directory. Use the same targets throughout, including snapshots.

| Starting state | Safe next step |
| --- | --- |
| Source alone is in scope | [Review the export](../source-review/SKILL.md) and leave the workbook untouched. |
| No export | Use `xlvba extract --list --timeout 120` to check identity if needed. Extract to a new directory with `xlvba extract --output vba_source --timeout 120`. |
| Both copies exist | Run `xlvba diff --comparison vba --timeout 120`. Inspect component statuses and establish the direction of each change before writing. |
| Workbook changes must be retained | Extract into a separate empty directory. Compare and merge only intended changes, including form assets and manifest entries. |
| Both changed and intent is ambiguous | Preserve both, report overlapping components and resolve their ownership before overwriting either. |

Before replacing files or writing the workbook, create a checkpoint with
`xlvba snapshot create --desc "before VBA sync"`. Record `data.snapshot_id`
and verify its workbook and source coverage with `xlvba snapshot info ID`.
Protect untracked or excluded content separately.

## Apply a reviewed source change

1. Follow the [VBA rules](../xlvba-toolchain/references/vba-rules.md). Run the full
   [source review](../source-review/SKILL.md) on the final tree. Resolve errors.
2. Run `xlvba inject --source vba_source --dry-run --timeout 120`. Inspect
   `data.changes`. Stop for missing manifest components, errors or unrelated
   changes. Reconcile the manifest with the export instead of deleting it.
3. If the target and preview still match the request, apply
   `xlvba inject --source vba_source --timeout 120` with backups enabled.
   For a single component, review the full preview first. `--component` and
   `--dry-run` cannot be combined.
4. Reopen through `xlvba diff --comparison vba --timeout 120`. Require each
   synchronized component to be `identical` or `equivalent` and account for
   every other difference against the initial comparison. Choose
   `--comparison text` for exact case and layout. Check binary form behavior
   separately when affected.
5. Use live lint for compiler evidence and an [authorized behavior test](../excel-workflow/SKILL.md)
   when needed. Report which checks passed and what remains unverified.

If a write fails or times out, preserve evidence and [diagnose](../vba-debug/SKILL.md)
first. Verify current state and any intervening work. For an intended rollback
check `xlvba snapshot diff ID`, restore the recorded ID with the default safety
snapshot and recheck the original state. A checksum failure or missing
archive blocks that restore. Never guess the checkpoint from recency.
