"""The command line."""

import argparse
import sys
from pathlib import Path

from . import VBAError, __version__, core, mac

HELP = """\
Read, change, debug and install VBA for Word, Excel and PowerPoint.

Usage:
    vba APP list [--file FILE]
    vba APP pull MACRO... [--file FILE] [-o OUT.bas]
    vba APP load CODE.bas
    vba APP run MACRO [ARG...] (--doc DOC | --new) [--in-place] [--timeout SEC]
    vba APP exec CODE.bas MACRO [ARG...] (--doc DOC | --new) [--in-place] [--timeout SEC]
    vba APP unload [--loader]
    vba APP install CODE.bas [--file FILE] [--module NAME] [--dry-run]
    vba APP status
    vba mcp
    APP             word, excel (xl) or powerpoint (ppt)
    list            Macros in your macro file
    pull            A macro with the procedures it uses, as text to edit
    load            Load the code into the running app as a dev add-in; again to update it
    run             Run a loaded macro
    exec            load, run and unload
    unload          Remove the dev add-in
    install         Put the code in your macro file (the app must be closed)
    status          Whether the app runs, the add-in is loaded, or a dialog is open
    mcp             Serve the same actions, except install, as an MCP server
    --file FILE     Macro file (default: Normal.dotm, PERSONAL.XLSB)
    --doc DOC       Run on this file, opened if needed
    --new           Run on a new blank file, left open
    --in-place      Excel: use the file itself instead of a copy
    --timeout SEC   How long a macro may take (default: 60)
    --loader        Excel: also remove the loader add-in
    --module NAME   Module for code that is not in the file yet
    --dry-run       Show the change without writing
    -V, --version   Show the version
    -h, --help      Show this help

Notes:
    1. What works where:
       Mac          everything
       Windows      list, pull and install, not yet tried on a real PC;
                    no live commands (load, run, exec, unload, status).
                    Test a change in the VBA editor, then install it.
                    Normal.dotm and PERSONAL.XLSB are looked for in
                    %APPDATA%\\Microsoft; use --file if yours is elsewhere.
       Linux        list, pull and install, with --file; not yet tried either
    2. PowerPoint has no default macro file: use --file or VBA_POWERPOINT_FILE.
       VBA_WORD_FILE and VBA_EXCEL_FILE replace the other defaults.
    3. A .pptm with a .ppam beside it: install updates both.
    4. Excel cannot undo a macro, so run and exec work on a copy of --doc. Word and PowerPoint use the file itself.
       A workbook that can hold macros (.xlsm, .xlsb, .xls) may prompt when opened, so it is not:
       save it as .xlsx, or open it yourself and use --in-place.
    5. Excel needs a restart the first time, for its loader add-in.
    6. install replaces the procedures in CODE.bas by name, adds those the file lacks, and leaves the rest alone.
       It never deletes one. It backs up, checks the result, then swaps the file in one step; undo is the backup.
    7. Backups (backups/) and Excel copies (copies/) are never deleted. They are here, unless VBA_HOME is set:
       Mac          ~/Library/Application Support/vba
       Windows      %LOCALAPPDATA%\\vba
       Linux        ~/.local/share/vba
    8. A dialog is reported, never clicked, and nothing more is sent to the app until it is gone.
       Seeing it needs the Accessibility permission, so live actions do too.

Example:
    Fix a macro you already have:
        vba word list                                             # 1. find it
        vba word pull Insert_FormattedTable -o box.bas            # 2. copy it out with its helpers
        (edit box.bas)                                            # 3. keep the names; no renaming needed
        vba word exec box.bas Insert_FormattedTable --doc t.docx  # 4. test, edit, repeat; or --new (Mac)
        vba word install box.bas --dry-run                        # 5. see the change
        vba word install box.bas                                  # 6. after quitting Word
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
            a.add_argument("--in-place", action="store_true")
            a.add_argument("--timeout", type=int, default=60)
        return a

    code, macro, args = ("code", {}), ("macro", {}), ("args", {"nargs": "*"})
    action("list", file=True)
    action("pull", ("names", {"nargs": "+"}), file=True).add_argument("-o", "--out")
    action("load", code)
    action("run", macro, args, where=True)
    action("exec", code, macro, args, where=True)
    action("unload").add_argument("--loader", action="store_true")
    a = action("install", code, file=True)
    a.add_argument("--module")
    a.add_argument("--dry-run", action="store_true")
    action("status")
    return p


def warn(answer):
    for w in answer.get("warnings", []):
        print(f"note: {w}", file=sys.stderr)


def do(o):
    host = core.get_host(o.app)
    if o.action == "list":
        answer = core.list_macros(host, o.file)
        print(answer["file"])
        for module, procs in answer["modules"].items():
            for p in procs:
                print(f"{module}\t{'private ' if p['private'] else ''}{p['kind']}\t{p['name']}")
    elif o.action == "pull":
        text = core.pull(host, o.names, o.file)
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
        where = {"doc": o.doc, "new": o.new, "in_place": o.in_place, "timeout": o.timeout}
        if o.action == "run":
            answer = core.run(host, o.macro, o.args, **where)
        else:
            answer = core.execute(host, core.read_code(o.code), o.macro, o.args, **where)
        warn(answer)
        print(f"ran {o.macro} on {answer['target']}{' (a copy)' if answer['copy'] else ''}", file=sys.stderr)
        if answer["result"]:
            print(answer["result"])
    elif o.action == "unload":
        if o.loader and host.key != "excel":
            raise VBAError("--loader is for excel")
        print("unloaded" if core.unload(host)["unloaded"] else "nothing was loaded")
        if o.loader:
            print("loader removed" if mac.remove_loader(host) else "no loader")
    elif o.action == "install":
        answer = core.install(host, core.read_code(o.code), o.file, o.module, o.dry_run)
        for f in answer["files"]:
            if answer["dry_run"]:
                print(f["diff"] or f"{f['file']}: no change")
                continue
            print(f"{f['file']}: " + (f"replaced {', '.join(f['replaced']) or 'none'}; "
                                      f"added {', '.join(f['added']) or 'none'}" if f["changed"] else "no change"))
            if f["changed"]:
                print(f"backup: {f['backup']}")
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
        if "-h" in argv or "--help" in argv:
            print(HELP, end="")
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
