"""Live control of Word, Excel and PowerPoint on a Mac, through AppleScript.

The dev add-in is a file that the app loads, unloads and loads again while it runs. An app reads the file
only when it loads it, so every change is: unload, replace the file, load.
"""

import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from urllib.parse import unquote

from . import Busy, VBAError, files, source
from .files import running

GROUP = Path.home() / "Library/Group Containers/UBF8T346G9.Office"
CONTENT = GROUP / "User Content.localized"
RESULT = GROUP / "vba_result.txt"       # the apps may write here without asking
RUNNER = "VBADevRun"
LOADER = CONTENT / "Startup.localized/Excel/VBALoader.xlam"
FOLDERS = {
    "word": CONTENT / "Startup.localized/Word",
    "excel": CONTENT / "Add-Ins.localized",
    "powerpoint": CONTENT / "Add-Ins.localized",
}
# files that can hold macros: opening one may prompt
MACRO_TYPES = (
    ".docm", ".dotm", ".doc", ".dot",
    ".xlsm", ".xlsb", ".xltm", ".xlam", ".xls", ".xlt", ".xla",
    ".pptm", ".potm", ".ppsm", ".ppam", ".ppt", ".pot", ".pps", ".ppa",
)
# what each app calls its open file and how it is told to load an add-in
ACTIVE = {"word": "active document", "excel": "active workbook", "powerpoint": "active presentation"}
VBA_ACTIVE = {"word": "ActiveDocument", "excel": "ActiveWorkbook", "powerpoint": "ActivePresentation"}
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

RUNNER_CODE = '''

Public Sub {runner}()
    Dim vbaDevOut As Variant
    Dim vbaDevText As String
    Dim vbaDevDoc As Object
    Dim vbaDevWas As Boolean
    Dim vbaDevLevel As Long
    On Error GoTo VBADevFail
    If Not VBADevTarget() Then
        VBADevReport "ERR", "the active file is not the target; nothing was run"
        Exit Sub
    End If
    {undo}
    {track}
    {call}
    On Error Resume Next
    {untrack}
    {undone}
    vbaDevText = "(a value that is not text)"
    vbaDevText = CStr(vbaDevOut)
    VBADevReport "OK", vbaDevText
    Exit Sub
VBADevFail:
    VBADevReport "ERR", "Error " & Err.Number & ": " & Err.Description
    {untrack}
    {undone}
End Sub
{undocode}
Private Sub VBADevUntrack(doc As Object, was As Boolean)
    On Error Resume Next
    doc.TrackRevisions = was
End Sub

Private Function VBADevTarget() As Boolean
    Dim p As String
    Dim want As String
    want = {tail}
    If want = "" Then
        VBADevTarget = ({active}.Path = "" And {active}.Name = {name})
    Else
        p = Replace(Replace(Replace({active}.FullName, ":", "/"), "%20", " "), "\\", "/")
        VBADevTarget = (StrComp(Right(p, Len(want)), want, vbTextCompare) = 0)
    End If
End Function

Private Sub VBADevReport(status As String, text As String)
    Dim f As Integer
    Dim i As Long
    Dim n As Long
    Dim out As String
    For i = 1 To Len(text)
        n = AscW(Mid(text, i, 1)) And &HFFFF&
        If n >= 32 And n <= 126 And n <> 92 Then
            out = out & ChrW(n)
        Else
            out = out & "\\u" & Right("0000" & Hex(n), 4)
        End If
    Next i
    f = FreeFile
    Open {result} For Output As #f
    Print #f, {nonce}
    Print #f, status
    Print #f, out
    Close #f
End Sub
'''


# before and after the macro: one undo step in Word, and Track Changes as asked, then as it was, also after an error
UNDO = {
    "word": ("vbaDevLevel = VBADevUndoStart()", "VBADevUndoEnd vbaDevLevel"),
    "powerpoint": ("", ""),     # makes a run one step by itself; has no StartNewUndoEntry on a Mac
    "excel": ("", ""),          # cannot undo a macro
}
UNDO_CODE = {
    "word": '''
Private Function VBADevUndoStart() As Long
    On Error Resume Next
    VBADevUndoStart = Application.UndoRecord.CustomRecordLevel
    Application.UndoRecord.StartCustomRecord {title}
End Function

Private Sub VBADevUndoEnd(level As Long)
    Dim i As Long
    On Error Resume Next
    For i = 1 To 20
        If Application.UndoRecord.CustomRecordLevel <= level Then Exit For
        Application.UndoRecord.EndCustomRecord
    Next i
End Sub
''',
    "powerpoint": "",
    "excel": "",
}
TRACK = """Set vbaDevDoc = ActiveDocument
    vbaDevWas = vbaDevDoc.TrackRevisions
    vbaDevDoc.TrackRevisions = {onoff}"""
UNTRACK = "VBADevUntrack vbaDevDoc, vbaDevWas"


def literal(text):
    """A VBA string expression; non-ASCII as ChrW, which any code page can hold."""
    data = text.encode("utf-16-le")
    units = [int.from_bytes(data[i:i + 2], "little") for i in range(0, len(data), 2)]
    parts, plain = [], ""
    for n in units:
        if 32 <= n <= 126:
            plain += '""' if n == 34 else chr(n)
        else:
            if plain:
                parts.append(f'"{plain}"')
            plain = ""
            parts.append(f"ChrW({n if n < 0x8000 else n - 0x10000})")
    if plain or not parts:
        parts.append(f'"{plain}"')
    return " & ".join(parts)


def decode(text):
    units = re.sub(r"\\u([0-9A-Fa-f]{4})", lambda m: chr(int(m[1], 16)), text)
    return units.encode("utf-16", "surrogatepass").decode("utf-16", "replace")


def require_mac():
    if sys.platform != "darwin":
        raise VBAError("load, run, exec, unload and status need a Mac so far; list, extract, apply, remove, restore and prune work here")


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
    """Text of the dialogs the app shows, and break mode, which blocks it as well. Needs the Accessibility permission of whatever runs this."""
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


def tell(host, body, *args, timeout=30):
    """Run an AppleScript body in the app, never while it shows a dialog. A dialog is reported, never clicked."""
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
    require_mac()
    if not running(host):
        subprocess.run(["open", "-a", host.app], check=True)
        for _ in range(30):
            time.sleep(1)
            try:
                osa(f'tell application "{host.app}" to get name', timeout=5)
                break
            except (VBAError, TimeoutError):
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
    require_mac()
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
    flag = FLAG[host.key]
    return tell(host, f'''repeat with i from 1 to (count add ins)
if name of add in i is (item 1 of argv) then return ({flag} of add in i) as text
end repeat
return "false"''', ADDIN[host.key]) == "true"


def set_loaded(host, on):
    path = str(dev_path(host))
    if host.key == "excel":
        answer = excel_call(host, "VBADevSet", path, host.dev, "on" if on else "off")
        if answer != "ok":
            raise VBAError(f"Excel: {answer}")
        return
    flag, name = FLAG[host.key], ADDIN[host.key]
    listed = tell(host, '''repeat with i from 1 to (count add ins)
if name of add in i is (item 1 of argv) then return "yes"
end repeat
return "no"''', name)
    if listed == "yes":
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
    path = dev_path(host)
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        built = files.build(host, code, Path(tmp) / host.dev)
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
    """Idempotent. Leaves nothing for the app to load at its next start, except the Excel loader."""
    require_mac()
    if running(host) and (host.key != "excel" or is_loaded(host)):
        set_loaded(host, False)
        if host.key == "word":
            tell(host, '''repeat with i from (count add ins) to 1 by -1
if name of add in i is (item 1 of argv) then delete add in i
end repeat''', ADDIN["word"])
    return remove(dev_path(host))


def remove_loader(host):
    require_mac()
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
    if not same_file(name, path):
        if path.suffix.lower() in MACRO_TYPES:
            raise VBAError(f"{path.name} can hold macros, so opening it may prompt: open it yourself first")
        subprocess.run(["open", "-a", host.app, str(path)], check=True)
        for _ in range(30):
            time.sleep(1)
            name = active(host)
            if same_file(name, path):
                break
        else:
            raise VBAError(f"{path.name} did not become the active file (it is {name or 'none'})")
    return name


def new_target(host):
    tell(host, BLANK[host.key])
    time.sleep(1)
    name = tell(host, f"return name of {ACTIVE[host.key]}")
    if "/" in name or ":" in name or "." in name:
        raise VBAError(f"expected a new file, but {name} is active")
    return name


def runner(host, code, macro, args, target, nonce, track=None):
    """The code with a caller that checks the target, catches errors and reports through a file."""
    procs = {p.name.lower(): p for p in source.procedures(code) if not p.kind.startswith("property")}
    proc = procs.get(macro.lower())
    if not proc:
        raise VBAError(f"no macro {macro} in the code; there is {', '.join(p.name for p in procs.values())}")
    given = ", ".join(literal(a) for a in args)
    call = f"vbaDevOut = {proc.name}({given})" if proc.kind == "function" else f"{proc.name} {given}".rstrip()
    saved = "/" in target
    tail = "/" + "/".join(unquote(target).split("/")[-2:]) if saved else ""
    values = {
        "runner": RUNNER, "call": call, "active": VBA_ACTIVE[host.key], "tail": literal(tail),
        "track": TRACK.replace("{onoff}", str(track == "on")) if track else "", "untrack": UNTRACK if track else "",
        "undo": UNDO[host.key][0], "undone": UNDO[host.key][1],
        "undocode": UNDO_CODE[host.key].replace("{title}", literal(f"VBA {proc.name}"[:60])),
        "name": literal("" if saved else target), "result": literal(str(RESULT)), "nonce": literal(nonce),
    }
    # in one pass: a value may itself hold braces
    text = re.sub(r"\{(\w+)\}", lambda m: values[m[1]], RUNNER_CODE)
    return source.normalize(code).rstrip() + text


def run(host, code, macro, args, target, timeout, track=None):
    nonce = files.stamp()
    load(host, runner(host, code, macro, args, target, nonce, track))
    RESULT.unlink(missing_ok=True)
    command = f'run VB macro macro name "{MACRO[host.key]}"'
    if host.key == "excel":
        command = f'run VB macro "{MACRO[host.key]}"'
    elif host.key == "powerpoint":
        command += " list of parameters {}"
    try:
        tell(host, command, timeout=timeout)
        if not RESULT.is_file():
            raise VBAError("the macro did not report back")
        lines = RESULT.read_text("ascii", "replace").splitlines()
    finally:
        RESULT.unlink(missing_ok=True)
    if len(lines) < 2 or lines[0] != nonce:
        raise VBAError("the report is not from this run")
    text = decode(lines[2]) if len(lines) > 2 else ""
    if lines[1] != "OK":
        raise VBAError(f"{macro}: {text}")
    return text
