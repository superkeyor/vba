"""The live backend of this platform: the module that loads, runs and unloads code in a running app.

A backend provides:
    prepare(host)           what the app needs before it starts, such as the Excel loader on a Mac
    start(host)             start the app if it does not run, and fail if it shows a dialog
    load(host, code)        build the dev add-in from code and the library, and load it; returns its path
    unload(host)            idempotent; whether there was a dev add-in file
    remove_loader(host)     whether there was a loader; one that has none returns False
    new_target(host)        open a new file; returns its name
    open_target(host, path) make path the active file; returns its full name as the app gives it
    open_named(host, name)  make the open, unsaved file name the active file; returns name
    close_target(host, name) close a file by the name the app gives it, without saving
    run(host, code, macro, args, target, timeout, track, snapshot)
                            load code with the caller from runner.build, run it and return its text, and
                            the text of the one-button messages it closed on the way
    status(host)            a dict with at least app, running, loaded, dev_file, dialog and work_files
    FILES                   files.WORK: the folder that the apps read and write without asking for access
    SNAPSHOTS               where Excel saves the workbook before each run, also without asking

The VBA comes from runner.build and is the same on every platform; only how it reaches the app differs.
"""

import sys

from . import VBAError

OFFLINE = "list, extract, apply, remove, restore and prune work here"


def folder(name):
    """FILES or SNAPSHOTS of this platform's backend, or None without one: prune runs everywhere."""
    if sys.platform == "darwin":
        from . import mac
        return getattr(mac, name)
    return None


def backend():
    if sys.platform == "darwin":
        from . import mac
        return mac
    if sys.platform == "win32":
        raise VBAError(f"load, run, exec, unload and status are not written for Windows yet; {OFFLINE}")
    raise VBAError(f"load, run, exec, unload and status need Microsoft Office, on a Mac or Windows; {OFFLINE}")
