# Working on xlvbatools

This checkout builds the library and the guidance shipped to other projects.
For tasks using Excel or VBA, start with the [operating rules](.agents/AGENTS.md)
and select one procedure from [xlvba-toolchain](.agents/skills/xlvba-toolchain/SKILL.md).
For a library change, start with the affected implementation and its tests.

## Make the change

- Check the current diff and preserve unrelated edits. Reproduce a defect with
  the smallest fixture that distinguishes the broken and correct behavior.
- Use the project `.venv`. Check `.venv\Scripts\xlvba.exe version` if the
  interpreter, source checkout or installed wheel might differ.
- Keep public imports, CLI JSON, and serialized schemas compatible. Update the
  relevant contract tests and docs when behavior changes. Keep COM proxies
  inside the worker and release them before Quit, including on exceptions.
- Edit packaged guidance under `src/xlvbatools/templates/agents/` and mirror
  only the changed files into `.agents/`. Both trees are tracked. Keep local
  release instructions, personal paths and consumer evidence out of the templates.

## Verify the claim

Run commands from the repository root with `.venv\Scripts\python.exe`.

| Change | Evidence |
| --- | --- |
| Logic or docs | Focused pytest case, then `scripts/test.py fast` |
| Python | `.venv\Scripts\ruff.exe check src tests scripts` and `.venv\Scripts\mypy.exe src/xlvbatools` |
| Templates, distribution or entry points | `scripts/test.py distribution` in a fresh consumer |
| Excel behavior | Start with `scripts/test.py excel-smoke` and use the relevant [native tiers](docs/testing.md) on disposable fixtures |
| Release | Follow [release validation](docs/release-validation.md) when requested |

Use one primary pytest marker per test. Keep temporary evidence under
`tmp_path` or the OS temp directory. External workbooks need an explicitly
selected path. Report what ran, what failed and which claims remain untested.
