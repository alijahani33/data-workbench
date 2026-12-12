# Contributing to Data Workbench

Thank you for your interest in contributing to **Data Workbench**! This guide outlines our workflow, engineering principles, and quality standards.

## Core Engineering Principles

1. **Zero-Dependency, Stdlib-First Design:** All bundled CLI scripts (`scripts/*.py`) must run cleanly on pure Python 3.10+ standard library without requiring third-party packages. Optional acceleration (such as `openpyxl`) may be used opportunistically with a full stdlib fallback.
2. **Non-Destructive by Default:** Never overwrite raw source files unless the user explicitly passes `--in-place`. Always emit structured reconciliation output.
3. **Security & Encoding Safety:**
   - Neutralize spreadsheet formula-injection triggers (`=`, `+`, `@`, `\t`, `\r`, and non-numeric `-`) on export and cleaning.
   - Keep SQLite queries strictly read-only by default (`?mode=ro` + `PRAGMA query_only = ON`) unless `--allow-write` is explicitly specified.
   - Preserve UTF-8/BOM compatibility (`utf-8-sig` for Excel-bound CSVs) and multilingual/Persian/Arabic Unicode fidelity.
4. **Cross-Platform Compatibility:** Scripts and tests must pass on Linux, macOS, and Windows with `PYTHONUTF8=1`.
5. **Skill Specification Compliance:** Keep `SKILL.md` YAML frontmatter valid (`name: data-workbench` and `description`), ensure all relative links in `SKILL.md` resolve to existing files, and keep `examples/` configs valid JSON.

## Development Workflow

1. **Fork** the repository and create a descriptive feature or fix branch from `main`:
   ```bash
   git checkout -b feat/your-feature-name
   ```
2. **Make your changes**, keeping diffs focused and well-documented.
3. **Add or update tests** in `tests/` using Python's built-in `unittest` module and `tempfile.TemporaryDirectory()` so no stray files are left behind.
4. **Run the test suite** from the repository root:
   ```bash
   python -m unittest discover -s tests -v
   ```
   On Windows PowerShell, you can also set `PYTHONUTF8=1`:
   ```powershell
   $env:PYTHONUTF8 = "1"
   python -m unittest discover -s tests -v
   ```
5. **Open a Pull Request** against `main` with a clear summary of what changed and why.

## Pull Request Checklist

- [ ] All tests pass locally (`python -m unittest discover -s tests -v`).
- [ ] No mandatory third-party dependencies were introduced.
- [ ] `SKILL.md` frontmatter and all relative links remain valid.
- [ ] New CLI flags or behaviors are documented in `SKILL.md` and `CHANGELOG.md`.
- [ ] No temporary artifacts, `__pycache__/`, or sample output files are committed.
