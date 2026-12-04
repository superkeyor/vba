"""The command line."""

import argparse
import sys
from pathlib import Path

from . import VBAError, __version__, core

HELP = """\
Read, change, debug and install VBA for Word, Excel and PowerPoint.

Usage:
    vba APP list [--file FILE] [--library]
    vba APP extract MACRO... [--file FILE] [-o OUT.bas]
    vba APP load CODE.bas
    vba APP run MACRO [ARG...] (--doc DOC | --new [--close]) [--track on|off] [--timeout SEC]
    vba APP exec CODE.bas MACRO [ARG...] (--doc DOC | --new [--close]) [--track on|off] [--timeout SEC]
    vba APP unload [--loader]
    vba APP apply CODE.bas [--file FILE] [--module NAME] [--dry-run]
    vba APP remove MACRO... [--file FILE] [--module NAME] [--dry-run]
    vba APP restore [BACKUP] [--file FILE] [--dry-run]
    vba APP status
    vba prune [--days N] [--dry-run]
    vba mcp
    vba help
    APP             word, excel (xl) or powerpoint (ppt)
    list            Macros in your macro file, or with --library the tool's own
    extract         A macro with the procedures and declarations it uses, as text to edit
    load            Load the code into the running app as a dev add-in; again to update it
    run             Run a macro of the code given to load, or of the library; that code stays loaded
    exec            Run a macro of CODE.bas in one step: load, run and unload
    unload          Remove the dev add-in
    apply           Replace or add macros in your macro file from CODE.bas (not while the app may have it
                    open, note 8)
    remove          Delete macros, or module-level declarations such as a Type or a Const, from your macro file
                    (note 8)
    restore         List the backups of your macro file, or put one back (note 8)
    status          Whether the app runs, the add-in is loaded, or a dialog is open
    prune           Permanently delete this tool's old backups, Excel snapshots and files for macros; your
                    macros are not touched
    mcp             Serve all the other commands as an MCP server
    help            Show this help
    --file FILE     Macro file (default: Normal.dotm, PERSONAL.XLSB)
    --library       The tool's own macros, such as VBAReadText, with how to call them
    --doc DOC       Run on this file, opened if needed; or, in Word and Excel, on an open file that was never
                    saved, by its name (such as Document2)
    --new           Run on a new blank file, left open
    --close         With --new: close the new file without saving after the run, also after an error
    --track on|off  Word: Track Changes for the run, then as it was (default: as the document has it)
    --timeout SEC   How long a macro may take, 1 to 600 (default: 60)
    --loader        Excel: also remove the loader add-in
    --module NAME   Module, when the names do not tell which one
    --days N        Delete only what is at least N days old (default: 30)
    --dry-run       Show the change without writing; the app may be open
    -V, --version   Show the version
    -h, --help      Show this help

Notes:
    1. What works where:
       Mac          everything
       Windows      list, extract, apply, remove, restore and prune,
                    not yet tried on a real PC;
                    no live commands (load, run, exec, unload, status).
                    Test a change in the VBA editor, then apply it.
                    Normal.dotm and PERSONAL.XLSB are looked for in
                    %APPDATA%\\Microsoft; use --file if yours is elsewhere.
       Linux        the same, with --file; not yet tried either
    2. PowerPoint has no default macro file: use --file or VBA_POWERPOINT_FILE.
       VBA_WORD_FILE and VBA_EXCEL_FILE replace the other defaults.
    3. A .pptm with a .ppam beside it: apply and remove change both; restore puts back one file at a time.
    4. run and exec change the open file and do not save it; the macro or you save it.
       In Word and PowerPoint each run is one undo step, also after an error. So a test that calls Undo inside
       its run undoes within that step, not an earlier run: to test undo, change the file in one run, then undo
       and check in later ones.
       Excel cannot undo a macro, so before each run it saves a snapshot of the workbook, unsaved changes too,
       in excel-snapshots/ (note 9), and keeps the newest 2 of each workbook name. An error names the one from
       before the run. To go back, close the workbook without saving and open the snapshot, or copy it over the file.
       Opening a file that can hold macros (.docm, .xlsm, .xls, .pptm and so on) may prompt, so open it yourself first.
    5. run or exec: exec reads CODE.bas every time, so use it to edit and test. run does not read the file again:
       after an edit, load it first. Use load and run for several macros of the same code, then unload.
       exec replaces what was loaded, and unloads it too, also after an error, but not while a dialog or timeout blocks.
    6. Excel needs a restart the first time, for its loader add-in.
    7. apply replaces the procedures in CODE.bas by name, adds those the file lacks, and leaves the rest alone.
       It never deletes one: after renaming a macro, remove the old name.
       The comments right above a procedure in CODE.bas come with it and replace the old ones; a procedure
       without any keeps the old ones. extract gives those comments too.
       Declarations the file lacks, Type and Enum blocks too, are added above its first procedure; one that
       would declare a name again differently, and #If and Option lines, are refused: change those in the editor.
       remove takes procedures and module-level declarations (Type, Enum, Const, variables, Declare), with the
       comments right above them, and names what still uses them. A line that declares several names
       (Dim a, b or Const A = 1: Const B = 2) goes only with all of them.
    8. apply and remove back up, check the result, then swap the file in one step. Undo is restore, which puts back
       the whole file, not only the macros, and backs up the current one first.
       None of them writes while the app runs and may have the file open: your macro file, any template or
       add-in (.dotm, .xlam, .ppam and the like, which the app loads from anywhere without a lock file), a file
       in Office's own folders, or a document with the app's lock file beside it (~$ and its name). Any other
       file they change while the app runs. A dry run works either way.
    9. The tool's folders: work-files/ (note 12), excel-snapshots/ (note 4), macro-archives/ (backups of macro
       files, note 8) and loaded-code/ (the source of what is loaded). prune deletes what is old in the first
       three, but keeps the newest snapshot and backup of each file name and files that are open.
       They are here; VBA_HOME moves macro-archives/ and loaded-code/, but on a Mac never the other two:
       Mac          ~/Library/Group Containers/UBF8T346G9.Office/vba
       Windows      %LOCALAPPDATA%\\vba
       Linux        ~/.local/share/vba
    10. A message with one button that a run or open causes (a compile error, an Excel alert, a MsgBox with OK)
        is closed, within about a second while the macro runs. Its text comes in the error ("the tool
        closed ..."), or as a note if the macro then finishes (closed in MCP).
        A dialog with a choice is reported, never clicked, and nothing more is sent to the app until it is gone.
        Seeing it needs the Accessibility permission, so live actions do too.
    11. The tool's own macros (list --library) are in every dev add-in, and run needs no load for them:
        vba word run VBAReplaceAll old new --doc t.docx. Code given to load or exec cannot reuse their names.
    12. Files that a macro reads or writes, such as a picture to insert or a PDF to export, go in work-files/,
        which status shows as work_files: copy them there first, give the macro that full path, and move exports
        out afterwards.
        Anywhere else the app asks for access to the file; the tool refuses it with Cancel, and the error says so.
    13. A file on OneDrive or SharePoint: the app knows it by its web address, so FullName and Path in a macro are
        web addresses, and an export or SaveAs built from them goes there. Give every path explicitly.
        --doc with its local path brings it to the front if it is open. After a macro saves, check the file on
        disk: the open file does not show where it was saved.
    14. Keep each macro self-contained, so it can be read, tested, applied and removed on its own: put its
        settings in Const lines inside it, and write a step that only it uses inline. A Private helper is for
        code that two or more procedures use, or that would make one procedure very long; a helper with one
        line of code is seldom worth one. When you change a macro, fold in the helpers only it uses, then remove
        them.
    15. Code given to exec or load can call your own macros with Application.Run; the first call in a module
        compiles that module, so it also checks it. Word on a Mac: a Function with arguments works only by its
        plain name, Application.Run("URLEncode", "a b"); "Normal.ThisDocument.URLEncode" fails with error 438.
        A Sub works either way.
    16. Word: while a document protected for filling in forms is open, nothing runs (load, run, exec), as Word
        would keep the add-in without its file and refuse every later command: close the form or unprotect it
        first, and work on an unprotected copy. status lists such documents, and an add-in entry left broken,
        which the next load or unload removes.

Example:
    Fix a macro you already have:
        vba word list                                             # 1. find it
        vba word extract Insert_FormattedTable -o box.bas         # 2. copy it out with its helpers
                                                                  # 3. edit box.bas in any editor; keep the names
        vba word exec box.bas Insert_FormattedTable --doc t.docx  # 4. test, edit, repeat; or --new (Mac)
        vba word apply box.bas --dry-run                          # 5. see the change
        vba word apply box.bas                                    # 6. after quitting Word
    A macro that uses the selection: select it in the file first, then exec.
"""


class Parser(argparse.ArgumentParser):
    def format_help(self):
        return HELP

    def error(self, message):
        raise VBAError(f"{message} (try --help)")


def parser():
    p = Parser(prog="vba")
    p.add_argument("-V", "--version", action="version", version=__version__)
    p.add_argument("app")
    actions = p.add_subparsers(dest="action", required=True)

    def action(name, *positional, file=False, where=False):
        a = actions.add_parser(name)
        for arg, kw in positional:
            a.add_argument(arg, **kw)
        if file:
            a.add_argument("--file")
        if where:
            a.add_argument("--doc")
            a.add_argument("--new", action="store_true")
            a.add_argument("--track", choices=("on", "off"))
            a.add_argument("--timeout", type=int, default=60)
            a.add_argument("--close", action="store_true")
        return a

    code, macro, args = ("code", {}), ("macro", {}), ("args", {"nargs": "*"})
    action("list", file=True).add_argument("--library", action="store_true")
    action("extract", ("names", {"nargs": "+"}), file=True).add_argument("-o", "--out")
    action("load", code)
    action("run", macro, args, where=True)
    action("exec", code, macro, args, where=True)
    action("unload").add_argument("--loader", action="store_true")
    for a in (action("apply", code, file=True), action("remove", ("names", {"nargs": "+"}), file=True)):
        a.add_argument("--module")
        a.add_argument("--dry-run", action="store_true")
    action("restore", ("backup", {"nargs": "?"}), file=True).add_argument("--dry-run", action="store_true")
    action("status")
    return p


def prune(argv):
    p = Parser(prog="vba prune")
    p.add_argument("--days", type=int, default=30)
    p.add_argument("--dry-run", action="store_true")
    o = p.parse_args(argv)
    answer = core.prune(o.days, o.dry_run)
    for f in answer["files"]:
        print(f"{'would delete' if answer['dry_run'] else 'deleted'} {f}")
    if not answer["files"]:
        print("nothing to delete")


def warn(answer):
    for w in answer.get("warnings", []):
        print(f"note: {w}", file=sys.stderr)


def do(o):
    host = core.get_host(o.app)
    if o.action == "list":
        answer = core.list_macros(host, o.file, o.library)
        if o.library:
            for m in answer["library"]:
                print("\n".join([m["usage"], *(f"    {line}" for line in m["about"])]))
            return
        print(answer["file"])
        for module, procs in answer["modules"].items():
            for p in procs:
                print(f"{module}\t{'private ' if p['private'] else ''}{p['kind']}\t{p['name']}")
    elif o.action == "extract":
        text = core.extract(host, o.names, o.file)
        if o.out:
            out = Path(o.out).expanduser()
            if out.exists():
                raise VBAError(f"{out} exists")
            out.write_text(text, encoding="utf-8")
            print(out)
        else:
            sys.stdout.write(text)
    elif o.action == "load":
        answer = core.load(host, core.read_code(o.code))
        warn(answer)
        print(f"loaded {answer['loaded']}")
    elif o.action in ("run", "exec"):
        where = {"doc": o.doc, "new": o.new, "timeout": o.timeout, "track": o.track, "close": o.close}
        if o.action == "run":
            answer = core.run(host, o.macro, o.args, **where)
        else:
            answer = core.execute(host, core.read_code(o.code), o.macro, o.args, **where)
        warn(answer)
        for m in answer.get("closed", []):
            print(f"note: the tool closed this message: {m}", file=sys.stderr)
        if "snapshot" in answer:
            print(f"note: the workbook as it was before this run: {answer['snapshot']}", file=sys.stderr)
        shut = " and closed it" if answer.get("target_closed") else ""
        print(f"ran {o.macro} on {answer['target']}{shut}", file=sys.stderr)
        if answer["result"]:
            print(answer["result"])
    elif o.action == "unload":
        answer = core.unload(host, o.loader)
        print("unloaded" if answer["unloaded"] else "nothing was loaded")
        if o.loader:
            print("loader removed" if answer["loader_removed"] else "no loader")
    elif o.action in ("apply", "remove"):
        if o.action == "apply":
            answer = core.apply(host, core.read_code(o.code), o.file, o.module, o.dry_run)
        else:
            answer = core.remove(host, o.names, o.file, o.module, o.dry_run)
        for f in answer["files"]:
            if f.get("used_by"):
                warn({"warnings": [f"still used in {Path(f['file']).name} by {', '.join(f['used_by'])}"]})
            if answer["dry_run"]:
                print(f["diff"] or f"{f['file']}: no change")
                continue
            done = "; ".join(f"{k} {', '.join(f[k]) or 'none'}" for k in ("replaced", "added", "removed") if k in f)
            print(f"{f['file']}: {done if f['changed'] else 'no change'}")
            if f["changed"]:
                print(f"backup: {f['backup']}")
    elif o.action == "restore":
        answer = core.restore(host, o.backup, o.file, o.dry_run)
        if not o.backup:
            print(answer["file"])
            print("\n".join(answer["backups"]) or "no backups")
            return
        warn(answer)
        if not answer["changed"]:
            print(f"{answer['file']}: no change")
        elif o.dry_run:
            print(answer["diff"] or f"{answer['file']}: the macros are the same, the rest of the file is not")
        else:
            print(f"{answer['file']}: restored {o.backup}\nbackup: {answer['backup']}")
    elif o.action == "status":
        for key, value in core.status(host).items():
            print(f"{key}\t{value}")


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if not argv:
        print(HELP, end="")
        return 0
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):      # Windows may not print every character of the code otherwise
            stream.reconfigure(encoding="utf-8")
    try:
        if argv == ["mcp"]:
            from . import mcp
            return mcp.serve()
        # plain help for anything that asks, also after an action
        if "-h" in argv or "--help" in argv or argv == ["help"] or (len(argv) == 2 and argv[1] == "help"):
            print(HELP, end="")
            return 0
        if argv[0] == "prune":
            prune(argv[1:])
            return 0
        do(parser().parse_args(argv))
    except VBAError as e:
        print(f"vba: {e}", file=sys.stderr)
        return 1
    except (OSError, KeyboardInterrupt) as e:
        print(f"vba: {e or 'stopped'}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
