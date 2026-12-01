# AGENTS.md - vba

Read `README.md` first. `HELP` in `vba/cli.py` is the only command reference.

- `source.py` handles VBA text, `files.py` Office files, `mac.py` live apps, `core.py` the actions. `cli.py` and `mcp.py` only translate.
- Keep `pyopenvba` the only dependency, pinned exactly. No virtual environment in this folder.
- Never click a dialog or change a macro security setting. Excel's `open workbook` and `Workbooks.Open` prompt; `AddIns` does not.
- Test nothing that opens a dialog (a compile error, `MsgBox`): only the user can close it.
- Send an app nothing while it shows a dialog or has not answered: Excel quits. All AppleScript goes through `tell`.
- Never address an add-in by index, or touch one that is not `VBADev` or `VBALoader`: users have their own.
- PowerPoint: `delete add in` fails, and a qualified macro name loads an unloaded add-in again.
- Backups never go beside the original: Excel opens everything in its startup folder.
- MCP mirrors the command line: a command or option goes in both.
- Tests use generated files only. Never test on the user's macro files or documents; copy them first.
- No personal paths or macros in this package.
