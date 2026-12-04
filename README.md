# vba

Read, change, debug and install VBA for Word, Excel and PowerPoint, from the command line or an MCP client.

- Reads and writes the macros inside Office files with [pyOpenVBA](https://pypi.org/project/pyopenvba/). No Office needed.
- On a Mac, loads changed code into the running app without a restart and runs it on one file.
- Adds, replaces and removes macros in your macro file: backed up, checked, and never while the app may have the
  file open.
- Comes with tested macros, such as reading a document's text or replacing text in every part of it
  (`vba APP list --library`).

## What works where

| | Mac | Windows | Linux |
|---|---|---|---|
| `list`, `extract`, `apply`, `remove`, `restore`, `prune` | Yes | Yes, but not yet tried on a real PC | Same, with `--file` |
| `load`, `run`, `exec`, `unload`, `status` | Yes | No | No |
| Default macro files | Found | Looked for in `%APPDATA%\Microsoft` | None |
| `mcp` | All commands | Same commands as above | Same commands as above |

Live control uses AppleScript, so it is Mac only; see [To do](#to-do) for Windows.
Until then, on Windows: test a change in the VBA editor, then `apply` it with the app closed.

## Run

```bash
uvx vba --help                        # needs only uv
uvx --from /path/to/vba vba --help    # from a checkout
```

`vba --help` is the reference for commands, defaults and limits.

## MCP

```json
{
    "command": "uvx",
    "args": ["vba", "mcp"]
}
```

The server runs VBA in your open Office apps, so a client can do whatever VBA can.
It mirrors the command line, so it can also change your macro files (`apply`, `remove`, `restore`) and permanently
delete backups (`prune`). Code comes as text (`code`) or as the path of a .bas file (`code_file`), which keeps long
code out of the conversation; `extract` gives text, so it has no `-o`.
Have the client ask before it calls anything but `help`, `status`, `list` and `extract`.
Before each Excel run the workbook is saved as a snapshot, Excel's only undo; other files the code opens are not.

## How live loading works

| | Dev add-in | Loaded by |
|---|---|---|
| Word | `VBADev.dotm` in the Word startup folder | AppleScript `add addin` |
| Excel | `VBADev.xlam` in the Add-Ins folder | A loader add-in in the Excel startup folder |
| PowerPoint | `VBADev.ppam` in the Add-Ins folder | AppleScript `register add in` |

Excel needs the loader because AppleScript can only open a workbook, which prompts to enable macros.
`AddIns.Add` does not prompt, but it must run from VBA already inside Excel. The loader is that VBA:
Excel opens it from the startup folder at launch, so only its first install needs a restart.
`VBADev.xlam` stays out of the startup folder, so each `load` works without a restart.

An app reads an add-in only when it loads it, so each update is unload, replace, load.
`exec` reads the code, loads it, runs one macro and unloads. `run` uses the code of the last `load`, not later edits
to the file, and leaves it loaded.
Both add a caller to the code that checks the target file, catches errors and returns a function's value.
The add-in also has a `VBALibrary` module with the tool's own macros, so `run` needs no `load` for those.

### Where the files go

`OFFICE` is `~/Library/Group Containers/UBF8T346G9.Office`, and `CONTENT` is `OFFICE/User Content.localized`.
`HOME` is the data folder in note 9 of `vba --help`: on a Mac `OFFICE/vba`, unless `VBA_HOME` is set.

| File | Location | Removed |
|---|---|---|
| Word dev add-in | `CONTENT/Startup.localized/Word/VBADev.dotm` | By `unload`, or at the end of `exec` |
| Excel dev add-in | `CONTENT/Add-Ins.localized/VBADev.xlam` | Same |
| PowerPoint dev add-in | `CONTENT/Add-Ins.localized/VBADev.ppam` | Same |
| Excel loader | `CONTENT/Startup.localized/Excel/VBALoader.xlam` | By `vba excel unload --loader`, with Excel closed |
| Loaded code | `HOME/loaded-code/APP.bas` | By `unload`, or at the end of `exec` |
| Macro result | `OFFICE/vba_result.txt` | After each run |
| Files for macros (pictures, exports) | `OFFICE/vba/work-files/` | By `vba prune`, except open ones |
| Excel snapshots, before each run | `OFFICE/vba/excel-snapshots/NAME-TIME.xlsx` | After each run, all but the newest 2 of each name; the rest by `vba prune`, except the newest |
| Macro file backups by `apply`, `remove` and `restore` | `HOME/macro-archives/NAME-TIME.EXT` | By `vba prune`, except the newest of each name |
| Files being read or built | System temp folder | When the step ends |

`--new` opens an unsaved file, and `--close` closes it again without saving after the run.
`--doc` also takes the name of an open file that was never saved, such as `Document2` (Word and Excel; PowerPoint
cannot bring a presentation to the front by name). If `exec` stops on a dialog or a timeout, the add-in stays until
`unload`.
After the app restarts, Word and Excel load an add-in that was not unloaded; PowerPoint does not.

### Prompts

- The tool's own add-ins loaded without an Enable Macros prompt in Word, Excel and PowerPoint on one Mac,
  with macros set to "disable with warning" (vba 0.1.2, December 2026). A Mac's very first use is not tested.
  Excel would prompt for an ordinary open, so the loader uses `AddIns`.
- A document that can hold macros (such as `.docm`, `.xlsm`, `.xlsb`, `.pptm`, or the older `.doc`, `.xls` and `.ppt`)
  may prompt when opened.
  The tool does not open it: open it yourself first.
- macOS asks to allow Accessibility (to see dialogs) and Automation (to control the app) for the terminal or
  MCP client.
- Office asks for access to a file that a macro opens or saves outside its own folders, such as a picture
  to insert or a PDF to export. The tool refuses with Cancel and
  says so in the error, because granting means choosing the file in a file picker. Copy such files into
  `~/Library/Group Containers/UBF8T346G9.Office/vba/work-files` (`status` shows it as `work_files`) first:
  Office reads and writes there without asking, and `prune` clears it.

## Limits

- Code that does not compile opens the VBA editor's message. The tool presses its OK, leaves break mode with
  Run > Reset (Excel, which comes to the front for it), and returns the message as the error.
  Excel names the error, such as "Syntax error"; Word and PowerPoint only say "Compile error in hidden module".
  Neither says which line.
  Some code that does not compile opens none, and the run fails with "the macro did not report back".
- Any other message with one button, such as Excel's "can't open two workbooks with the same name" or a `MsgBox`
  with only OK, is closed the same way, within about a second while the macro runs (the tool looks once a second
  instead of waiting for the macro, which waits on the message). Its text comes in the error, or as a note
  (MCP: `closed`) when the macro then finishes, and the MCP instructions ask the agent to tell you about it at the end.
  A dialog with a choice (Yes and No, Debug, Save) you answer. Until then the tool sends the app nothing,
  because Excel quits on a command sent during a dialog.
  Leaving break mode needs the editor's English menu names, and telling Cancel and Stop apart English button
  names; in another language, you reset it, and a lone Cancel may be pressed.
- Excel opens no two workbooks of the same name: `run` and `exec` say so before they try. A workbook that is
  already open is brought to the front instead, also when Excel knows it by its OneDrive web address.
- OneDrive and SharePoint files: in a macro, `FullName` and `Path` are web addresses, so an export or `SaveAs`
  built from them goes to SharePoint. Give macros explicit local paths, and check the file on disk after a save.
- An endless loop blocks the app.
- Excel: `load` needs an open workbook; a hidden one such as PERSONAL.XLSB does not count.
  `run` and `exec` open theirs first.
- A macro acts on the active file. The target is checked just before it runs.
- `--track on` or `off` is Word only. Without it the document keeps its own setting.
  Word does not mark every change (some formatting and objects).
  The setting is put back after the run or an error, but not if you stop the macro from a dialog.
- Undo of what a macro did: in Word and PowerPoint each run is one step. Excel has none, so the tool keeps
  snapshots of the workbook from before the last 2 runs instead.
  Files a macro writes or deletes cannot be undone.
- No breakpoints or stepping; use the VBA editor for those.

## To do

- Windows: live commands, possibly through COM. That takes one new `windows.py` with the functions that
  `live.py` lists, and one line in `live.py` to choose it. The VBA in `runner.py` stays as it is. Ideas, none tried:
    - `Application.Run`, and `AddIns.Add` with `Installed` or `Loaded`, are available to COM directly,
      so Excel may not need the loader.
    - Calling COM from PowerShell would keep pyOpenVBA the only dependency; pywin32 would add one.
    - Check what macro prompts appear under COM without changing security settings, and find another way to
      see dialogs than the Mac's Accessibility.
- Windows and Linux: try `list`, `extract`, `apply`, `remove`, `restore` and `prune` on real machines.

## Test

From the project folder, without bytecode files (the folder may sync) or uv's build lines:

```bash
# the tests
PYTHONDONTWRITEBYTECODE=1 uv run -q --no-project --with-editable . --with pytest pytest -p no:cacheprovider
# the command line of this checkout, here
PYTHONDONTWRITEBYTECODE=1 uv run -q --no-project --with-editable . vba word --help
```

From any folder, `uvx -q --from /path/to/vba vba` runs the checkout too: the `cache-keys` in `pyproject.toml` make
uv rebuild it after each change to the code, and it runs from uv's cache, so it writes nothing here.

## Publish

`bash publish.sh --help`

## License

AGPL-3.0-or-later
