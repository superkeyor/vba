"""The VBA that runs the user's code: the same on every platform.

A caller is added to the code. It checks that the active file is the target, makes the run one undo step
where the app allows, or in Excel saves a snapshot of the workbook first, turns Track Changes on or off if asked,
catches errors and reports to a file.
"""

import re
from urllib.parse import unquote

from . import VBAError, library, source

RUNNER = "VBADevRun"
VBA_ACTIVE = {"word": "ActiveDocument", "excel": "ActiveWorkbook", "powerpoint": "ActivePresentation"}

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
    {snapshot}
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
{undocode}{snapcode}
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
# Excel instead of undo: a copy of the workbook as it is, unsaved changes too, before the macro changes it
SNAPSHOT = """vbaDevText = VBADevSnapshot({path})
    If vbaDevText <> "" Then
        VBADevReport "ERR", "could not save a snapshot of the workbook, so nothing was run: " & vbaDevText
        Exit Sub
    End If"""
SNAPSHOT_CODE = '''
Private Function VBADevSnapshot(p As String) As String
    On Error Resume Next
    ActiveWorkbook.SaveCopyAs p
    If Err.Number <> 0 Then VBADevSnapshot = "Error " & Err.Number & ": " & Err.Description
End Function
'''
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


def build(host, code, macro, args, target, nonce, result, track=None, snapshot=""):
    """The code with a caller that checks the target, catches errors and reports to the file result.

    target is the full name of the file to run on, or the name of a new one.
    snapshot, Excel only: where to save a copy of the workbook before the macro runs.
    """
    if snapshot and host.key != "excel":
        raise VBAError("a snapshot is for excel")
    known = source.procedures(code) + [p for p in source.procedures(library.code(host)) if not p.private]
    procs = {p.name.lower(): p for p in known if not p.kind.startswith("property")}
    proc = procs.get(macro.lower())
    if not proc:
        raise VBAError(f"no macro {macro} in the code; there is {', '.join(p.name for p in procs.values())}")
    given = ", ".join(literal(a) for a in args)
    call = f"vbaDevOut = {proc.name}({given})" if proc.kind == "function" else f"{proc.name} {given}".rstrip()
    target = target.replace("\\", "/")
    saved = "/" in target
    tail = "/" + "/".join(unquote(target).split("/")[-2:]) if saved else ""
    values = {
        "runner": RUNNER, "call": call, "active": VBA_ACTIVE[host.key], "tail": literal(tail),
        "track": TRACK.replace("{onoff}", str(track == "on")) if track else "", "untrack": UNTRACK if track else "",
        "undo": UNDO[host.key][0], "undone": UNDO[host.key][1],
        "undocode": UNDO_CODE[host.key].replace("{title}", literal(f"VBA {proc.name}"[:60])),
        "name": literal("" if saved else target), "result": literal(str(result)), "nonce": literal(nonce),
        "snapshot": SNAPSHOT.replace("{path}", literal(str(snapshot))) if snapshot else "",
        "snapcode": SNAPSHOT_CODE if snapshot else "",
    }
    # in one pass: a value may itself hold braces
    text = re.sub(r"\{(\w+)\}", lambda m: values[m[1]], RUNNER_CODE)
    return source.normalize(code).rstrip() + text
