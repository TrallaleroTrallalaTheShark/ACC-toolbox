# Claude Code Guidelines - ACC-toolbox

Refer to `AGENTS.md` for full project architecture and rules.

## Core Rules:
1. Preserve financial data files: `Thu__chi_tien.xlsx`, `Hóa đơn đầu vào/`.
2. Windows UTF-8 encoding: Always use `utf-8` explicitly when reading/writing files.
3. Keep tools registered in `core/registry.py`.
4. **Mandatory Changelog**: Always document your changes in `CHANGELOG.md` under the current date `[YYYY-MM-DD]` after making modifications.
