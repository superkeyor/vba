# AGENTS.md - vba

Read `README.md` first. `HELP` in `vba/cli.py` is the only command reference.

- `source.py` handles VBA text, `files.py` Office files, `runner.py` the VBA that runs code, `core.py` the actions.
  `live.py` picks the live backend of the platform (`mac.py`; Windows to do). `cli.py` and `mcp.py` only translate.
- Keep `pyopenvba` the only dependency, pinned exactly. No virtual environment in this folder.
- Never click a dialog or change a macro security setting. The one exception is `mac.dismiss_vba_error`: after a run
  of ours, a single Microsoft Visual Basic dialog with one button (a compile error), then Run > Reset.
  Excel's `open workbook` and `Workbooks.Open` prompt; `AddIns` does not.
- Test nothing that opens another dialog (`MsgBox`, a runtime error with Debug): only the user can close it.
  Compile errors may be tested live, on new files.
- Send an app nothing while it shows a dialog or has not answered: Excel quits. All AppleScript to the app goes
  through `tell`; System Events scripts only read windows, except in `mac.dismiss_vba_error`.
- Never address an add-in by index, or touch one that is not `VBADev` or `VBALoader`: users have their own.
- PowerPoint: `delete add in` fails, and a qualified macro name loads an unloaded add-in again.
- Backups never go beside the original: Excel opens everything in its startup folder.
- MCP mirrors the command line: a command or option goes in both.
- Tests use generated files only. Never test on the user's macro files or documents; copy them first.
- No personal paths or macros in this package.
- Library macros (`vba/macros/APP.bas`, see `library.py`): add one only for a task that generated code keeps getting
  wrong or that comes up often. Public names `VBA...`, private `VBALib...`; arguments `As String`, returning text;
  no module-level declarations; the comments right above are its help. Test each live with `exec` on a new file,
  with code that builds the content first: headers, footers, text boxes, tables, notes.
