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
    vba APP run MACRO [ARG...] (--doc DOC | --new) [--track on|off] [--in-place] [--timeout SEC]
    vba APP exec CODE.bas MACRO [ARG...] (--doc DOC | --new) [--track on|off] [--in-place] [--timeout SEC]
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
    extract         A macro with the procedures it uses, as text to edit
    load            Load the code into the running app as a dev add-in; again to update it
    run             Run a macro of the code given to load, or of the library; that code stays loaded
    exec            Run a macro of CODE.bas in one step: load, run and unload
    unload          Remove the dev add-in
    apply           Replace or add macros in your macro file from CODE.bas (the app must be closed)
    remove          Delete macros from your macro file (the app must be closed)
    restore         List the backups of your macro file, or put one back (then the app must be closed)
    status          Whether the app runs, the add-in is loaded, or a dialog is open
    prune           Permanently delete this tool's old backups and Excel copies; your macros are not touched
    mcp             Serve all the other commands as an MCP server
    help            Show this help
    --file FILE     Macro file (default: Normal.dotm, PERSONAL.XLSB)
    --library       The tool's own macros, such as VBAReadText, with how to call them
    --doc DOC       Run on this file, opened if needed
    --new           Run on a new blank file, left open
    --track on|off  Word: Track Changes for the run, then as it was (default: as the document has it)
    --in-place      Excel: use the file itself instead of a copy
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
    4. Excel cannot undo a macro, so run and exec work on a copy of --doc. Word and PowerPoint use the file itself.
       In Word and PowerPoint each run is one undo step, also after an error.
       Opening a file that can hold macros (.docm, .xlsm, .xls, .pptm and so on) may prompt, so open it yourself first.
       In Excel also use --in-place, or save it as .xlsx.
    5. run or exec: exec reads CODE.bas every time, so use it to edit and test. run does not read the file again:
       after an edit, load it first. Use load and run for several macros of the same code, then unload.
       exec replaces what was loaded, and unloads it too, also after an error, but not while a dialog or timeout blocks.
    6. Excel needs a restart the first time, for its loader add-in.
    7. apply replaces the procedures in CODE.bas by name, adds those the file lacks, and leaves the rest alone.
       It never deletes one: after renaming a macro, remove the old name.
       remove also takes the comments right above a macro, and names the macros that still use it.
    8. apply and remove back up, check the result, then swap the file in one step. Undo is restore, which puts back
       the whole file, not only the macros, and backs up the current one first.
    9. Backups (backups/) and Excel copies (copies/) stay until prune, which keeps the newest backup of each file name
       and copies that are open. They are here, unless VBA_HOME is set:
       Mac          ~/Library/Application Support/vba
       Windows      %LOCALAPPDATA%\\vba
       Linux        ~/.local/share/vba
    10. A compile error's message is closed and returned as the error. Any other dialog is reported, never
        clicked, and nothing more is sent to the app until it is gone.
        Seeing it needs the Accessibility permission, so live actions do too.
    11. The tool's own macros (list --library) are in every dev add-in, and run needs no load for them:
        vba word run VBAReplaceAll old new --doc t.docx. Code given to load or exec cannot reuse their names.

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
            a.add_argument("--in-place", action="store_true")
            a.add_argument("--timeout", type=int, default=60)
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
        where = {"doc": o.doc, "new": o.new, "in_place": o.in_place, "timeout": o.timeout, "track": o.track}
        if o.action == "run":
            answer = core.run(host, o.macro, o.args, **where)
        else:
            answer = core.execute(host, core.read_code(o.code), o.macro, o.args, **where)
        warn(answer)
        print(f"ran {o.macro} on {answer['target']}{' (a copy)' if answer['copy'] else ''}", file=sys.stderr)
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
