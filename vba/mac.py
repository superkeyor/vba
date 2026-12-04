"""Live control of Word, Excel and PowerPoint on a Mac, through AppleScript.

The dev add-in is a file that the app loads, unloads and loads again while it runs. An app reads the file
only when it loads it, so every change is: unload, replace the file, load.
"""

import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
from pathlib import Path
from urllib.parse import unquote

from . import Busy, VBAError, files, library, source
from .files import running
from .runner import RUNNER, build, decode

GROUP = files.OFFICE
CONTENT = GROUP / "User Content.localized"
RESULT = GROUP / "vba_result.txt"       # the apps may write here without asking
FILES = GROUP / "vba" / files.WORK      # and read here: files that macros use, so that no app asks for access
SNAPSHOTS = GROUP / "vba" / files.SNAPSHOTS     # Excel: the workbook before each run, saved by the runner
ACCESS = "needs access to the file"     # the app asks for access to a file outside FILES
LOADER = CONTENT / "Startup.localized/Excel/VBALoader.xlam"
FOLDERS = {
    "word": CONTENT / "Startup.localized/Word",
    "excel": CONTENT / "Add-Ins.localized",
    "powerpoint": CONTENT / "Add-Ins.localized",
}
# what each app calls its open file and how it is told to load an add-in
ACTIVE = {"word": "active document", "excel": "active workbook", "powerpoint": "active presentation"}
BLANK = {"word": "make new document", "excel": "make new workbook", "powerpoint": "make new presentation"}
FLAG = {"word": "installed", "powerpoint": "loaded"}
ADDIN = {"word": "VBADev.dotm", "powerpoint": "VBADev"}
MACRO = {"word": RUNNER, "excel": f"VBADev.xlam!{RUNNER}", "powerpoint": f"VBADev.ppam!{RUNNER}"}

LOADER_CODE = '''
Public Function VBADevSet(p As String, n As String, onoff As String) As String
    Dim a As AddIn
    On Error GoTo Fail
    If onoff = "on" Then
        Set a = AddIns.Add(p)
        a.Installed = True
        VBADevSet = "ok"
        Exit Function
    End If
    For Each a In AddIns
        If a.Name = n Then a.Installed = False
    Next a
    VBADevSet = "ok"
    Exit Function
Fail:
    VBADevSet = "error " & Err.Number & ": " & Err.Description
End Function

Public Function VBADevGet(n As String) As String
    Dim a As AddIn
    VBADevGet = "no"
    For Each a In AddIns
        If a.Name = n Then If a.Installed Then VBADevGet = "yes"
    Next a
End Function
'''

def osa(script, *args, timeout=30):
    try:
        done = subprocess.run(["osascript", "-", *map(str, args)], input=script, text=True,
                              capture_output=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        raise TimeoutError from None
    if done.returncode:
        raise VBAError(re.sub(r"^\d+:\d+: execution error: ", "", done.stderr.strip()))
    return done.stdout.rstrip("\n")


def dialogs(host):
    """Text of the dialogs the app shows, and break mode, which blocks it as well.

    Needs the Accessibility permission of whatever runs this.
    """
    script = '''on run argv
tell application "System Events" to tell process (item 1 of argv)
    set o to ""
    repeat with w in windows
        set s to ""
        try
            set s to subrole of w
        end try
        if s is "AXDialog" or s is "AXSystemDialog" then
            set o to o & "[" & (name of w) & "] "
            try
                repeat with t in static texts of w
                    set o to o & (value of t) & " "
                end repeat
            end try
        else if (name of w) contains "[break]" then
            set o to o & "[" & (name of w) & "] the VBA editor is in break mode: stop it with Run > Reset "
        end if
    end repeat
    return o
end tell
end run'''
    if not running(host):
        return ""
    try:
        return osa(script, host.app, timeout=10).replace("\r", " ").strip()
    except TimeoutError:
        raise Busy(f"cannot see whether {host.app} shows a dialog") from None
    except VBAError as e:
        raise VBAError(f"cannot see whether {host.app} shows a dialog; allow Accessibility for this terminal "
                       f"in System Settings > Privacy & Security ({e})") from None


def check_free(host):
    shown = dialogs(host)
    if shown:
        raise Busy(f"{host.app} is waiting on a dialog; answer it yourself: {shown}")


# a message with one button after an action of ours: the only dialogs the tool closes.
# It needs no answer, so OK changes nothing but lets the app go on; Cancel or Stop would.
# The one exception: a request for access to a file is refused with Cancel, and the file belongs in FILES.
CLOSE = '''on run argv
tell application "System Events" to tell process (item 1 of argv)
    set shown to {}
    repeat with w in windows
        set s to ""
        try
            set s to subrole of w
        end try
        if s is "AXDialog" or s is "AXSystemDialog" then set end of shown to w
    end repeat
    if (count shown) is not 1 then return ""
    set w to item 1 of shown
    set texts to value of static texts of w
    set o to ""
    repeat with i from 1 to count texts
        set t to item i of texts
        if not (i is 1 and t is "Microsoft Visual Basic" and (count texts) > 1) then set o to o & t & " "
    end repeat
    if o is "" then set o to name of w
    if o contains (item 2 of argv) then
        click button "Cancel" of w
        return o
    end if
    if (count buttons of w) is not 1 then return ""
    if (name of button 1 of w) is in {"Cancel", "Stop"} then return ""
    click button 1 of w
    return o
end tell
end run'''
RESET = '''on run argv
tell application "System Events" to tell process (item 1 of argv)
    repeat with w in windows
        if (name of w) contains "[break]" then
            set frontmost to true
            perform action "AXRaise" of w
            delay 0.5
            click menu item "Reset" of menu 1 of menu bar item "Run" of menu bar 1
            return "reset"
        end if
    end repeat
    return ""
end tell
end run'''


def close_message(host):
    """Close the app's message if it shows exactly one dialog with one button that is not Cancel or Stop,
    or refuse its request for access to a file.

    Returns its text, or "" when there is none or the dialog is anything else, which is left for the user.
    """
    try:
        return " ".join(osa(CLOSE, host.app, ACCESS, timeout=10).split())
    except (TimeoutError, VBAError):
        return ""


def closed_note(host, closed):
    """The lines that tell the user which messages the tool closed, for an error or a warning."""
    note = "".join(f"\nthe tool closed {host.app}'s message: {m}" for m in closed)
    if any(ACCESS in m for m in closed):
        note += (f"\nthe tool refused the access with Cancel: copy the file into {FILES} "
                 "(the app reads it there without asking), use that path, and run again")
    return note


def close_messages(host):
    """Close the messages that an action of ours caused, one after another, and leave the VBA editor's break mode.

    Returns their texts, [] when the first dialog is not one to close.
    Raises Busy when a dialog that only the user may answer stays.
    """
    closed = []
    for _ in range(5):
        message = close_message(host)
        if not message:
            break
        closed.append(message)
        time.sleep(1)
    if not closed:
        return closed
    shown = dialogs(host)
    for _ in range(5):          # a compile error stops Excel in break mode; Word and PowerPoint do not
        if "[break]" not in shown:
            break
        try:                    # the editor's menus take a moment to answer
            osa(RESET, host.app, timeout=10)
        except (TimeoutError, VBAError):
            pass
        time.sleep(1)
        shown = dialogs(host)
    if shown:
        raise Busy(f"{host.app} still waits; answer it yourself: {shown}" + closed_note(host, closed))
    return closed


def tell(host, body, *args, timeout=30):
    """Run an AppleScript body in the app, never while it shows a dialog. A dialog is reported, never clicked here."""
    check_free(host)
    script = (f'on run argv\nwith timeout of {timeout} seconds\ntell application "{host.app}"\n{body}\n'
              "end tell\nend timeout\nend run")
    try:
        return osa(script, *args, timeout=timeout + 5)
    except (TimeoutError, VBAError) as e:
        check_free(host)
        if isinstance(e, TimeoutError) or "(-1712)" in str(e):
            raise Busy(f"{host.app} did not answer within {timeout} seconds; it may still be running") from None
        raise


def start(host):
    if not running(host):
        subprocess.run(["open", "-a", host.app], check=True)
        for _ in range(30):
            time.sleep(1)
            try:                # nothing to the app while it shows a dialog at launch: check_free reports it
                if dialogs(host):
                    break
                osa(f'tell application "{host.app}" to get name', timeout=5)
                break
            except (VBAError, TimeoutError):     # not ready yet
                pass
        time.sleep(4)
    check_free(host)


# --- the add-in --------------------------------------------------------------------------------

def dev_path(host):
    return FOLDERS[host.key] / host.dev


def excel_call(host, name, *args):
    given = " ".join(f"arg{i} (item {i} of argv)" for i in range(1, len(args) + 1))
    return tell(host, f'return run VB macro "VBALoader.xlam!{name}" {given}', *args)


def loader_code():
    if not LOADER.is_file():
        return None
    with files.Project(files.HOSTS["excel"], LOADER) as p:
        return source.normalize(p.modules().get("Module1", "")).strip()


def ensure_loader(host):
    """Excel loads add-ins without a prompt only from code in its startup folder."""
    if loader_code() != LOADER_CODE.strip():
        if running(host):
            raise VBAError("Excel needs a small loader add-in in its startup folder: quit Excel and run this again "
                           "(only the first time)")
        LOADER.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as tmp:
            shutil.copyfile(files.build(host, LOADER_CODE.lstrip("\n"), Path(tmp) / LOADER.name), LOADER)
    start(host)
    try:
        excel_call(host, "VBADevGet", host.dev)
    except Busy:
        raise
    except VBAError:
        raise VBAError("Excel has not loaded the loader add-in: quit Excel and run this again") from None


# Word and PowerPoint: our add-in among the app's own list, and where. An entry whose file is gone may still
# give its name but no other property, or give nothing and only be named in AppleScript's error.
FIND = """repeat with i from 1 to (count add ins)
set vbaName to ""
try
set vbaName to name of add in i
on error e
if e contains ("\\"" & (item 1 of argv) & "\\"") then return "broken " & i
end try
if vbaName is (item 1 of argv) then
try
get ({flag} of add in i) as text
return "ok " & i
on error
return "broken " & i
end try
end if
end repeat
return "none 0\""""
FORMS = "allow only form fields"


def entry(host):
    """("ok" | "broken" | "none", its position in the app's list or 0). In Word an entry whose file is gone is
    broken even while it still answers: Word then refuses to change or delete it by name. PowerPoint keeps
    such an entry after every run (it cannot delete add-ins) and handles it."""
    state, position = tell(host, FIND.replace("{flag}", FLAG[host.key]), ADDIN[host.key]).split()
    if state == "ok" and host.key == "word" and not dev_path(host).exists():
        state = "broken"
    return state, int(position)


def forms_protected(host):
    """Names of the open Word documents protected for filling in forms."""
    if host.key != "word":
        return []
    # not "found" or "names": Word's own terms
    names = tell(host, f"""set vbaForms to ""
repeat with i from 1 to (count documents)
if ((protection type of document i) as text) is "{FORMS}" then set vbaForms to vbaForms & (name of document i) & linefeed
end repeat
return vbaForms""")
    return [n for n in names.splitlines() if n]


def refuse_forms(host, doing):
    """Word ignores removing an add-in while a document protected for forms is open: the entry would stay,
    without its file, and break every later command."""
    names = forms_protected(host)
    if names:
        raise VBAError(f"Word cannot {doing} while a document protected for filling in forms is open: "
                       f"{', '.join(names)}. Close it, or remove its protection (Review > Restrict Editing > "
                       "Stop Protection), then run this again; to run a macro on such a document, use an "
                       "unprotected copy")


def drop_broken(host, position):
    """Delete an entry for our add-in whose file is gone. Word refuses it by name, so it goes by the position
    where FIND saw it, checked again to hold our add-in first."""
    if host.key != "word":
        raise VBAError(f"{host.app} lists {ADDIN[host.key]} without its file: remove it in Tools > Add-ins")
    refuse_forms(host, "remove a broken add-in entry")
    tell(host, """set vbaName to ""
try
set vbaName to name of add in (item 1 of argv as integer)
on error e
set vbaName to e
end try
if vbaName is (item 2 of argv) or vbaName contains ("\\"" & (item 2 of argv) & "\\"") then
delete add in (item 1 of argv as integer)
end if""", str(position), ADDIN[host.key])
    if entry(host)[0] == "broken":
        raise VBAError(f"Word kept a broken entry for {ADDIN[host.key]}: quit Word, start it, and run this again")


def is_loaded(host):
    if not running(host):
        return False
    if host.key == "excel":
        try:
            return excel_call(host, "VBADevGet", host.dev) == "yes"
        except Busy:
            raise
        except VBAError:    # no loader
            return False
    if entry(host)[0] != "ok":
        return False
    return tell(host, f'return ({FLAG[host.key]} of add in (item 1 of argv)) as text', ADDIN[host.key]) == "true"


def set_loaded(host, on):
    path = str(dev_path(host))
    if host.key == "excel":
        answer = excel_call(host, "VBADevSet", path, host.dev, "on" if on else "off")
        if answer != "ok":
            raise VBAError(f"Excel: {answer}")
        return
    flag, name = FLAG[host.key], ADDIN[host.key]
    state, position = entry(host)
    if state == "broken":
        drop_broken(host, position)
        state = "none"
    if state == "ok":
        tell(host, f'set {flag} of add in (item 1 of argv) to {"true" if on else "false"}', name)
    elif on and host.key == "word":
        tell(host, 'add addin file name (item 1 of argv) install true', path)
    elif on:
        tell(host, 'register add in (item 1 of argv)\nset loaded of add in (item 2 of argv) to true', path, name)
    if is_loaded(host) != on:
        raise VBAError(f"{host.app} did not {'load' if on else 'unload'} {host.dev}")


def load(host, code):
    if host.key == "excel":
        ensure_loader(host)
        # AddIns.Add fails without one (error 1004); a hidden workbook does not count
        if not active(host):
            raise VBAError("Excel has no open workbook, and needs one to load an add-in: open any workbook first")
    else:
        start(host)
        refuse_forms(host, "load and later remove the add-in")
    path = dev_path(host)
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        built = files.build(host, code, Path(tmp) / host.dev, {library.MODULE: library.code(host)})
        set_loaded(host, False)
        # a new file moved into place, never one changed under an app that has it open
        part = path.with_name(f".vba-{files.stamp()}.tmp")
        shutil.copyfile(built, part)
        os.replace(part, path)
    set_loaded(host, True)
    return path


def remove(path):
    """A file of ours, and the lock file that a crash of the app leaves beside it."""
    had = path.exists()
    path.unlink(missing_ok=True)
    path.with_name("~$" + path.name).unlink(missing_ok=True)
    return had


def unload(host):
    """Idempotent. Leaves nothing for the app to load at its next start, except the Excel loader.

    Word: its entry goes first, loaded or not, and the file only once the entry is gone: an entry left
    without its file breaks every later command, so if Word keeps the entry, the file stays too.
    """
    if running(host) and host.key == "word":
        state, position = entry(host)
        if state != "none":
            refuse_forms(host, "remove the add-in")
        if state == "broken":
            drop_broken(host, position)
        elif state == "ok":
            tell(host, 'set installed of add in (item 1 of argv) to false\ndelete add in (item 1 of argv)', ADDIN["word"])
            if entry(host)[0] != "none":
                raise VBAError(f"Word kept its entry for {ADDIN['word']}, so its file stays: "
                               "quit Word, start it, and run unload again")
    elif running(host) and (host.key != "excel" or is_loaded(host)):
        set_loaded(host, False)
    return remove(dev_path(host))


def remove_loader(host):
    if running(host):
        raise VBAError("quit Excel first")
    return remove(LOADER)


# --- the target ---------------------------------------------------------------------------------

def posix(name):
    """A full name as the app gives it, as a path; web addresses (OneDrive) and new files as they are."""
    if name.startswith(("/", "http:", "https:")) or ":" not in name:
        return name
    volume, rest = name.split(":", 1)
    root = Path("/Volumes") / volume
    base = "" if not root.exists() or root.resolve() == Path("/") else str(root)
    return base + "/" + rest.replace(":", "/")


def active(host):
    try:
        name = tell(host, f"return full name of {ACTIVE[host.key]}")
    except Busy:
        raise
    except VBAError:        # no file is open
        return ""
    return "" if name == "missing value" else posix(name)   # Excel says so instead


def same_file(name, path):
    """Whether the active file is path. OneDrive files go by a web address, matched from its end."""
    if name.startswith(("http:", "https:")):
        remote = unquote(name).split("/Documents/", 1)
        tail = remote[1].split("/") if len(remote) == 2 else []
        return len(tail) >= 2 and list(path.parts[-len(tail):]) == tail
    return name.startswith("/") and os.path.exists(name) and os.path.samefile(name, path)


def open_target(host, path):
    """Make path the active file and return its full name as the app gives it."""
    name = active(host)
    if same_file(name, path):
        return name
    if host.key == "excel" and bring_open_workbook(host, path):
        how = "come to the front"
    else:
        if path.suffix.lower() in files.MACRO_TYPES:
            raise VBAError(f"{path.name} can hold macros, so opening it may prompt: open it yourself first")
        subprocess.run(["open", "-a", host.app, str(path)], check=True)
        how = "open"
    for _ in range(30):
        time.sleep(1)
        try:
            name = active(host)
        except Busy:
            closed = close_messages(host)
            if not closed:
                raise
            raise VBAError(f"{host.app} did not open {path.name}" + closed_note(host, closed)) from None
        if same_file(name, path):
            return name
    raise VBAError(f"{path.name} did not {how} as the active file (it is {name or 'none'})")


def bring_open_workbook(host, path):
    """Bring path to the front if Excel has it open; whether it does.

    Excel knows a OneDrive workbook by its web address, and opening its local path again would open a second
    one, which Excel refuses with a dialog. So does any other workbook of the same name.
    """
    # by number: "repeat with w in workbooks" fails with error -50, at least while only a hidden
    # workbook such as PERSONAL.XLSB is open
    listed = tell(host, '''set o to ""
repeat with i from 1 to (count workbooks)
set o to o & (name of workbook i) & tab & (full name of workbook i) & linefeed
end repeat
return o''')
    for line in filter(None, listed.split("\n")):
        name, _, full = line.partition("\t")
        full = posix(full)
        if same_file(full, path):
            tell(host, "activate object workbook (item 1 of argv)", name)
            return True
        if name.lower() == path.name.lower():
            raise VBAError(f"Excel already has another workbook named {path.name} open ({full}): close it, "
                           "or rename one of them")
    return False


OBJECT = {"word": "document", "excel": "workbook", "powerpoint": "presentation"}


def open_named(host, name):
    """Make the open, unsaved file name (such as Document2) the active file and return its name."""
    if host.key == "powerpoint":
        raise VBAError("PowerPoint cannot bring a presentation to the front by name: save it, and give its path")
    if "." in name:
        raise VBAError(f"{name}: give the full path of a saved file; a name alone is for an unsaved one")
    # Word cannot loop over its documents ("repeat with d in documents"), but lists their names
    listed = tell(host, f'''set AppleScript's text item delimiters to linefeed
return (name of every {OBJECT[host.key]}) as text''').split("\n")
    if name not in listed:
        raise VBAError(f"no open file {name}; open are: {', '.join(n for n in listed if n) or 'none'}")
    if active(host) != name:
        tell(host, f"activate object {OBJECT[host.key]} (item 1 of argv)", name)
    if active(host) != name:
        raise VBAError(f"{name} did not come to the front")
    return name


def close_target(host, name):
    """Close a file of this run without saving, by the name the app gives it."""
    tell(host, f"close {OBJECT[host.key]} (item 1 of argv) saving no", name)


def new_target(host):
    tell(host, BLANK[host.key])
    time.sleep(1)
    name = tell(host, f"return name of {ACTIVE[host.key]}")
    if "/" in name or ":" in name or "." in name:
        raise VBAError(f"expected a new file, but {name} is active")
    return name


POLL = 1     # seconds between looks for a message while a macro runs


def watched(host, command, timeout):
    """Send command, which runs a macro, and close the messages it shows while it runs, instead of only once
    the timeout is over: the app waits on a message, so the command would not return before.

    Returns (texts of the messages closed, the error the command raised or None).
    Raises Busy as soon as a dialog that only the user may answer stays; the command may still be waiting then.
    """
    outcome = {}

    def send():
        try:
            tell(host, command, timeout=timeout)
        except Exception as e:      # any error: it is raised again in the caller's thread
            outcome["error"] = e
    worker = threading.Thread(target=send, daemon=True)
    worker.start()
    closed = []
    while True:
        worker.join(POLL)
        if not worker.is_alive():
            return closed, outcome.get("error")
        try:
            closed += close_messages(host)
        except Busy as e:
            raise Busy(f"{e}{closed_note(host, closed)}") from None


def run(host, code, macro, args, target, timeout, track=None, snapshot=""):
    nonce = files.stamp()
    load(host, build(host, code, macro, args, target, nonce, RESULT, track, snapshot))
    RESULT.unlink(missing_ok=True)
    command = f'run VB macro macro name "{MACRO[host.key]}"'
    if host.key == "excel":
        command = f'run VB macro "{MACRO[host.key]}"'
    elif host.key == "powerpoint":
        command += " list of parameters {}"
    check_free(host)        # so that a dialog seen below comes from this run
    try:
        closed, error = watched(host, command, timeout)
        if isinstance(error, Busy):
            closed += close_messages(host)
        # once a message was closed, the app's own error says little ("Can't continue run VB macro" after a
        # compile error): what the macro reported, or that it did not finish, is the answer below
        if error and not closed:
            raise error
        if closed and not RESULT.is_file():
            # after a message such as a MsgBox the macro goes on; after a compile error it never ran
            for _ in range(5):
                time.sleep(1)
                if RESULT.is_file():
                    break
                closed += close_messages(host)
            else:
                hint = ""
                if any("hidden module" in m for m in closed):
                    hint = ("\nWord and PowerPoint say \"hidden module\" of any compile error: "
                            "look for a typo or a name that does not exist")
                raise VBAError(f"{macro}: did not finish" + closed_note(host, closed) + hint) from None
            time.sleep(0.5)     # the macro writes its report in one go, last
        if not RESULT.is_file():
            raise VBAError("the macro did not report back")
        lines = RESULT.read_text("ascii", "replace").splitlines()
    finally:
        RESULT.unlink(missing_ok=True)
    if len(lines) < 2 or lines[0] != nonce:
        raise VBAError("the report is not from this run")
    text = decode(lines[2]) if len(lines) > 2 else ""
    if lines[1] != "OK":
        raise VBAError(f"{macro}: {text}" + closed_note(host, closed))
    return text, closed


def prepare(host):
    """Before the app starts: Excel needs its loader add-in. Before a run: the folder for files that macros use."""
    FILES.mkdir(parents=True, exist_ok=True)
    if host.key == "excel":
        SNAPSHOTS.mkdir(parents=True, exist_ok=True)
        ensure_loader(host)


def status(host):
    FILES.mkdir(parents=True, exist_ok=True)
    on = running(host)
    shown = dialogs(host) if on else ""
    answer = {"app": host.app, "running": on, "loaded": "unknown" if shown else is_loaded(host),
              "dev_file": dev_path(host).exists(), "dialog": shown, "work_files": str(FILES)}
    if host.key == "word" and on and not shown:
        answer["broken_entry"] = entry(host)[0] == "broken"
        answer["forms_protected"] = forms_protected(host)
    if host.key == "excel":
        answer["loader"] = LOADER.exists()
    return answer
