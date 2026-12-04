# AGENTS.md - vba

Read `README.md` first. `HELP` in `vba/cli.py` is the only command reference.
Run the tests and this checkout's command line only as README's Test section shows.
After every change to `vba/`, `tests/` or `pyproject.toml`, run the tests before calling the work done, and fix
what fails: `publish.sh` does not run them. A change to `mac.py` also needs a live check of the changed path in the
real app, on generated files in the work folder, with this checkout's command line.
Leave the version in `pyproject.toml` alone: `publish.sh` bumps it.

- `source.py` handles VBA text, `files.py` Office files, `runner.py` the VBA that runs code, `core.py` the actions.
  `live.py` picks the live backend of the platform (`mac.py`; Windows to do). `cli.py` and `mcp.py` only translate.
- Keep `pyopenvba` the only dependency, pinned exactly. No virtual environment in this folder.
- Never click a dialog or change a macro security setting. The one exception is `mac.close_messages`: after an
  action of ours, a single dialog with one button that is not Cancel or Stop (a message: a compile error, an Excel
  alert, a `MsgBox` with OK), then Run > Reset if the VBA editor is in break mode; and a request for access to a
  file, refused with Cancel (never granted: such files belong in `mac.FILES`). Other dialogs with a choice stay.
  Excel's `open workbook` and `Workbooks.Open` prompt; `AddIns` does not.
- Test nothing that opens a dialog with a choice (a runtime error with Debug, `MsgBox` with Yes and No): only
  the user can close it.
  Compile errors may be tested live, on new files.
- Send an app nothing while it shows a dialog or has not answered: Excel quits. All AppleScript to the app goes
  through `tell`; System Events scripts only read windows, except in `mac.close_messages`.
- Never address an add-in by index, or touch one that is not `VBADev` or `VBALoader`: users have their own.
  One exception, `mac.drop_broken`: a Word entry for `VBADev.dotm` without its file refuses every command by name
  (error -10006), so it is deleted by the position where `mac.FIND` saw it, checked again to name `VBADev.dotm`.
- Word ignores `delete add in` while a document protected for forms is open: `mac.refuse_forms` stops load and
  unload then, and unload deletes the file only once Word has let go of the entry.
- AppleScript: loop over an app's collections by number (`repeat with i from 1 to (count workbooks)`), never
  `repeat with w in workbooks`: Word fails on documents, and Excel on workbooks (error -50, at least while only
  a hidden workbook is open). Avoid variable names that are the app's own terms (`found` is Word's).
- PowerPoint: `delete add in` fails, and a qualified macro name loads an unloaded add-in again.
- Backups never go beside the original: Excel opens everything in its startup folder.
- MCP mirrors the command line: a command or option goes in both.
- Tests use generated files only. Never test on the user's macro files or documents; copy them first.
  `tests/conftest.py` moves the Office folder into each test's own and refuses real AppleScript and the real
  Office folder: the tests run after every change, while the user works, so either would drive their apps or make
  macOS ask the program running the tests for a permission.
- No personal paths or macros in this package.
- Library macros (`vba/macros/APP.bas`, see `library.py`): add one only for a task that generated code keeps getting
  wrong or that comes up often. Public names `VBA...`, private `VBALib...`; arguments `As String`, returning text;
  no module-level declarations; the comments right above are its help. Test each live with `exec` on a new file,
  with code that builds the content first: headers, footers, text boxes, tables, notes.
