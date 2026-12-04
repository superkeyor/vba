"""The actions behind both the command line and the MCP server."""

import difflib
import os
import re
import sys
from datetime import datetime, timedelta
from pathlib import Path

from . import Busy, VBAError, files, library, live, mac, runner, source


def get_host(name):
    key = name.lower()
    key = {"ppt": "powerpoint", "xl": "excel"}.get(key, key)
    if key not in files.HOSTS:
        raise VBAError(f"unknown app {name}; use word, excel or powerpoint")
    return files.HOSTS[key]


def default_file(key):
    if sys.platform == "darwin":
        return {"word": mac.CONTENT / "Templates.localized/Normal.dotm",
                "excel": mac.CONTENT / "Startup.localized/Excel/PERSONAL.XLSB"}.get(key)
    if sys.platform == "win32" and os.environ.get("APPDATA"):
        office = Path(os.environ["APPDATA"]) / "Microsoft"
        return {"word": office / "Templates/Normal.dotm", "excel": office / "Excel/XLSTART/PERSONAL.XLSB"}.get(key)
    return None


def macro_file(host, given=None):
    """The file that holds the user's own macros."""
    path = given or os.environ.get(f"VBA_{host.key.upper()}_FILE")
    if not path:
        path = default_file(host.key)
    if not path:
        raise VBAError(f"name the macro file with --file or VBA_{host.key.upper()}_FILE")
    return files.check(host, path)


def read_code(path):
    """A .bas file: UTF-8, or the Mac encoding that the VBA editor exports."""
    path = Path(path).expanduser()
    if not path.is_file():
        raise VBAError(f"no such file: {path}")
    data = path.read_bytes()
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("mac_roman")


def dev_source(host):
    return files.home() / files.LOADED / f"{host.key}.bas"


def list_macros(host, file=None, library_only=False):
    if library_only:
        return {"library": library.macros(host)}
    path = macro_file(host, file)
    with files.Project(host, path) as p:
        return {"file": str(path), "modules": {
            m: [{"name": x.name, "kind": x.kind, "private": x.private} for x in ps]
            for m, ps in p.procedures().items()}}


def extract(host, names, file=None):
    path = macro_file(host, file)
    with files.Project(host, path) as p:
        module = None
        for m, ps in p.procedures().items():
            if names[0].lower() in {x.name.lower() for x in ps}:
                module = m
                break
        if module is None:
            raise VBAError(f"{names[0]} is not in {path.name}")
        return source.extract(p.modules()[module], names)


def check_dev(host, code, file=None):
    """Refuse what would run by itself; warn about what may behave differently in an add-in."""
    code = source.normalize(code)
    procs = source.procedures(code)
    if not procs:
        raise VBAError("the code has no procedure")
    auto = [p.name for p in procs if source.AUTO.match(p.name)]
    if auto:
        raise VBAError(f"{host.app} could run {', '.join(auto)} by itself: rename or leave out")
    reserved = [p.name for p in procs if p.name.lower().startswith("vbadev")]
    if reserved:
        raise VBAError(f"names starting with VBADev are used by this tool: {', '.join(reserved)}")
    taken = [p.name for p in procs if p.name.lower() in library.names(host)]
    if taken:
        raise VBAError(f"the tool's library has {', '.join(taken)} (see list --library): rename yours")
    warnings = []
    plain = "\n".join(source.without_comment(line) for line in code.split("\n"))
    for word in ("ThisDocument", "ThisWorkbook", "Me"):
        if re.search(rf"(?<![\w.]){word}\b", plain, re.I):
            warnings.append(f"{word} means the add-in here, not the file the code came from")
    try:
        with files.Project(host, macro_file(host, file)) as p:
            theirs = {x.name.lower() for ps in p.procedures().values() for x in ps if not x.private}
    except VBAError:
        theirs = set()
    same = [p.name for p in procs if not p.private and p.name.lower() in theirs]
    if same:
        warnings.append(f"also in your macro file: {', '.join(same)}; run and exec use the code given here, "
                        "but a button or shortcut may run either while the add-in is loaded")
    return warnings


def load(host, code):
    warnings = check_dev(host, code)
    path = live.backend().load(host, source.normalize(code))
    keep = dev_source(host)
    keep.parent.mkdir(parents=True, exist_ok=True)
    keep.write_text(source.normalize(code), encoding="utf-8")
    return {"loaded": str(path), "warnings": warnings}


SNAPSHOTS_KEPT = 2      # per workbook name: Excel's undo for the last runs


def target(host, doc=None, new=False):
    """(full name of the active target, its path or None for a new file)"""
    if new == bool(doc):
        raise VBAError("say what to run on: --doc PATH or --new")
    backend = live.backend()
    backend.start(host)
    if new:
        return backend.new_target(host), None
    path = Path(doc).expanduser()
    if "/" not in doc and not path.exists():
        return backend.open_named(host, doc), None      # an open file that was never saved, such as Document2
    path = path.resolve()
    if not path.is_file():
        raise VBAError(f"no such file: {path}")
    return backend.open_target(host, path), path


def check_run(host, code, macro, args=(), doc=None, new=False, timeout=60, track=None, close=False):
    """Everything about a run that needs no app, so that a mistake sends it nothing. Returns the warnings."""
    if track not in (None, "on", "off"):
        raise VBAError("--track: on or off")
    if track and host.key != "word":
        raise VBAError("--track is for word")
    if new == bool(doc):
        raise VBAError("say what to run on: --doc PATH or --new")
    if close and not new:
        raise VBAError("--close is for --new")
    if not 1 <= timeout <= 600:
        raise VBAError("--timeout: 1 to 600")
    warnings = check_dev(host, code) if code.strip() else []     # none: a library macro
    # fail on a wrong macro name before anything opens
    runner.build(host, code, macro, args, "", "", "")
    return warnings


def run_code(host, code, macro, args=(), doc=None, new=False, timeout=60, track=None, close=False, warnings=None):
    """warnings: those of check_run, when the caller has checked already."""
    if warnings is None:
        warnings = check_run(host, code, macro, args, doc, new, timeout, track, close)
    backend = live.backend()
    # before the target, which would start the app without it
    backend.prepare(host)
    name, path = target(host, doc, new)
    # Excel cannot undo a macro: the workbook as it was, unsaved changes too, instead
    snapshot = backend.SNAPSHOTS / f"{path.stem}-{files.stamp()}{path.suffix}" if host.key == "excel" and path else None
    try:
        result, closed = backend.run(host, source.normalize(code), macro, list(args), name, timeout, track,
                                     str(snapshot or ""))
    except Busy:
        raise                   # the app waits on a dialog: nothing more goes to it, the new file stays
    except VBAError as e:
        note = shut(host, name) if close else ""
        if snapshot and snapshot.is_file():
            raise type(e)(f"{e}{note}\nthe workbook as it was before this run: {snapshot}") from None
        if note:
            raise type(e)(f"{e}{note}") from None
        raise
    finally:
        if snapshot:
            trim_snapshots(snapshot.parent, path.name)
    if close:
        note = shut(host, name)
        if note:
            warnings.append(note.strip())
    answer = {"result": result, "target": str(path or name), "warnings": warnings}
    if close:
        answer["target_closed"] = not note
    if snapshot:
        answer["snapshot"] = str(snapshot)
    if closed:
        answer["closed"] = [f"{host.app}: {m}" for m in closed]
    return answer


def shut(host, name):
    """Close the new file of a run without saving. Returns "" or a line saying why it stays open."""
    try:
        live.backend().close_target(host, name)
    except VBAError as e:
        return f"\n{name} stays open: {e}"
    return ""


def trim_snapshots(folder, name, keep=SNAPSHOTS_KEPT):
    """Delete all but the newest snapshots of a workbook name."""
    mine = [path for path, original, _ in files.stamped(folder) if original.lower() == name.lower()]
    for path in mine[keep:]:
        path.unlink(missing_ok=True)


def run(host, macro, args=(), **where):
    keep = dev_source(host)
    if keep.is_file():
        code = keep.read_text(encoding="utf-8")
    elif macro.lower() in {m["name"].lower() for m in library.macros(host)}:
        code = ""
    else:
        raise VBAError("nothing is loaded: use load first, or exec")
    return run_code(host, code, macro, args, **where)


def execute(host, code, macro, args=(), **where):
    # outside the try: a mistake in the options or the code loads nothing, so there is nothing to unload
    warnings = check_run(host, code, macro, args, **where)
    try:
        answer = run_code(host, code, macro, args, **where, warnings=warnings)
    except Busy as e:
        raise Busy(f"{e}\nThe add-in is still loaded: once {host.app} is free, run unload.") from None
    except BaseException as e:
        try:
            unload(host)
        except VBAError as u:
            raise VBAError(f"{e}\nand the add-in could not be unloaded: {u}") from None
        raise
    unload(host)
    return answer


def unload(host, loader=False):
    if loader and host.key != "excel":
        raise VBAError("--loader is for excel")
    backend = live.backend()
    answer = {"unloaded": backend.unload(host)}
    dev_source(host).unlink(missing_ok=True)
    if loader:
        answer["loader_removed"] = backend.remove_loader(host)
    return answer


def status(host):
    return live.backend().status(host)


def rewrite(host, file, edit, dry_run):
    """Change one module of the user's macro file: backed up, checked, and not while the app may have it open.

    edit(project) gives the module, its text before and after, and what to report.
    """
    path = macro_file(host, file)
    targets = [path]
    if path.suffix.lower() == ".ppam" and path.with_suffix(".pptm").exists():
        raise VBAError(f"use --file {path.with_suffix('.pptm')}: it is the source, and the .ppam is updated with it")
    if path.suffix.lower() == ".pptm" and path.with_suffix(".ppam").exists():
        targets.append(path.with_suffix(".ppam"))
    if not dry_run:
        require_closed(host, targets)

    projects = [files.Project(host, t) for t in targets]
    try:
        # everything is checked before anything is written
        plans = []
        for p in projects:
            where, old, text, report = edit(p)
            plans.append({"project": p, "module": where, **report, "diff": diff(f"{p.path.name}:{where}", old, text),
                          "new": p.saved(where, text) if text != old else None})
        answer = []
        for plan in plans:
            p = plan.pop("project")
            new = plan.pop("new")
            plan["file"] = str(p.path)
            plan["changed"] = bool(new)
            if new and not dry_run:
                if p.path.read_bytes() != p.original.read_bytes():
                    raise VBAError(f"{p.path.name} changed meanwhile; nothing more was written")
                plan["backup"] = str(files.backup(p.path))
                files.replace(p.path, new)
            answer.append(plan)
        return {"dry_run": dry_run, "files": answer}
    finally:
        for p in projects:
            p.__exit__()


def require_closed(host, paths):
    """Refuse while the app runs and may have one of paths open."""
    if not files.running(host):
        return
    held = [p for p in paths if may_be_open(host, p)]
    if held:
        raise VBAError(f"quit {host.app} first: it may have {held[0].name} open, so it would not see the change, "
                       "and could overwrite it")


# an app loads these as add-ins or global templates from any folder, and leaves no lock file beside them
LOADED_TYPES = (".dotm", ".dot", ".xlam", ".xla", ".ppam", ".ppa")


def may_be_open(host, path):
    """Whether the running app may have path open: the user's macro file, an add-in or template, anything in the
    app's own folders, or a file with the lock file that the app puts beside an open document (~$ and the name,
    or the name without its first two letters when that is long)."""
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() in LOADED_TYPES:
        return True
    mine = [default_file(host.key), os.environ.get(f"VBA_{host.key.upper()}_FILE")]
    if any(m and Path(m).expanduser().resolve() == path for m in mine):
        return True
    if sys.platform == "darwin":
        folders = [files.OFFICE]
    elif sys.platform == "win32" and os.environ.get("APPDATA"):
        folders = [Path(os.environ["APPDATA"]) / "Microsoft"]
    else:
        folders = []
    if any(path.is_relative_to(Path(f).expanduser().resolve()) for f in folders):
        return True
    return any(path.with_name(lock).exists() for lock in ("~$" + path.name, "~$" + path.name[2:]))


def diff(name, old, new):
    return "".join(difflib.unified_diff(old.splitlines(True), new.splitlines(True), name, f"{name} (new)", n=1))


def apply(host, code, file=None, module=None, dry_run=False):
    """Put procedures in the user's macro file."""
    code = source.normalize(code)
    names = [p.name for p in source.procedures(code)]
    if not names:
        raise VBAError("the code has no procedure")

    def edit(project):
        where = project.module_for(names, module)
        old = project.modules()[where].replace("\r\n", "\n")
        text, replaced, added = source.merge(old, code)
        return where, old, text, {"replaced": replaced, "added": added}
    return rewrite(host, file, edit, dry_run)


def remove(host, names, file=None, module=None, dry_run=False):
    """Take procedures and module-level declarations (Type, Enum, Const, variables, Declare) out of the
    user's macro file."""
    def edit(project):
        modules = {m: t.replace("\r\n", "\n") for m, t in project.modules().items()}
        held = {m: source.names_in(t) for m, t in modules.items()}
        wanted = {n.lower() for n in names}
        missing = [n for n in names if not any(n.lower() in h for h in held.values())]
        if missing:
            raise VBAError(f"not found: {', '.join(missing)}")
        if module:
            where = project.module_for(names, module)
        else:
            holders = [m for m, h in held.items() if wanted & h]
            if len(holders) != 1:
                raise VBAError(f"name the module with --module: {', '.join(holders)}")
            where = holders[0]
        text, removed = source.remove(modules[where], names)
        keys = {n.lower() for n in removed}
        users = sorted({p.name for m, ps in project.procedures().items() for p in ps
                        if not (m == where and p.name.lower() in keys) and source.called(p, keys)})
        # a Type or constant may also be used by the declarations that stay, such as Dim x As DateMatch
        for m, t in {**modules, where: text}.items():
            if source.words_of("\n".join(source.declarations(t))) & keys:
                users.append(f"the declarations of {m}")
        return where, modules[where], text, {"removed": removed, "used_by": users}
    return rewrite(host, file, edit, dry_run)


def restore(host, name=None, file=None, dry_run=False):
    """List the backups of a macro file, or put one back as the whole file."""
    path = macro_file(host, file)
    found = {p.name: p for p, original, _ in files.stamped(files.ARCHIVES) if original == path.name}
    if not name:
        return {"file": str(path), "backups": list(found)}
    if name not in found:
        raise VBAError(f"no backup {name} of {path.name}; run restore without a name to list them")
    if not dry_run:
        require_closed(host, [path])
    answer = {"file": str(path), "dry_run": dry_run, "changed": found[name].read_bytes() != path.read_bytes()}
    other = path.with_suffix({".pptm": ".ppam", ".ppam": ".pptm"}.get(path.suffix.lower(), path.suffix))
    answer["warnings"] = [f"{other.name} beside it is not restored"] if other != path and other.exists() else []
    with files.Project(host, found[name]) as p:
        after = p.modules()     # a damaged backup fails here
    if dry_run:
        with files.Project(host, path) as p:
            before = p.modules()
        answer["diff"] = "".join(
            diff(f"{path.name}:{m}", before.get(m, "").replace("\r\n", "\n"), after.get(m, "").replace("\r\n", "\n"))
            for m in sorted({*before, *after}))
    elif answer["changed"]:
        answer["backup"] = str(files.backup(path))
        files.replace(path, found[name])
    return answer


def prune(days=30, dry_run=False):
    """Delete old backups, Excel snapshots and files for macros, but never the newest backup or snapshot of a
    file or a file that is open."""
    if not 0 <= days <= 36500:
        raise VBAError("--days: 0 to 36500")
    limit = datetime.now() - timedelta(days=days)
    old = []
    for folder in (files.ARCHIVES, live.folder("SNAPSHOTS")):
        kept = set()
        for path, original, when in files.stamped(folder) if folder else ():
            if original in kept and when <= limit:
                old.append(path)
            kept.add(original)
    shared = live.folder("FILES")
    if shared and shared.is_dir():
        for path in sorted(shared.rglob("*")):
            if path.is_symlink() or not path.is_file() or path.name.startswith("~$"):
                continue
            info = path.stat()      # when it came into the folder: a copy may keep an old modification time
            when = datetime.fromtimestamp(max(info.st_mtime, getattr(info, "st_birthtime", 0)))
            if when <= limit and not path.with_name("~$" + path.name).exists():
                old.append(path)
    if not dry_run:
        for path in old:
            path.unlink()
    return {"dry_run": dry_run, "files": [str(p) for p in old]}
