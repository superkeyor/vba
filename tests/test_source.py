import pytest

from vba import VBAError, source

MODULE = '''Attribute VB_Name = "Module1"
Option Explicit
Private Const LIMIT = 3

' Says hello
Sub Hello()
Attribute Hello.VB_ProcData.VB_Invoke_Func = "h\\n14"
    ' End Sub in a comment, and Unused in one
    MsgBox Text("End Sub")
End Sub

Private Function Text( _
    s As String) As String
    Text = s
End Function

Property Get Size() As Long
    Size = LIMIT
End Property
Property Let Size(v As Long)
End Property

'Sub Old()
'End Sub
Sub Unused(): End Sub
'''


def test_procedures():
    found = source.procedures(MODULE)
    assert [(p.name, p.kind, p.private) for p in found] == [
        ("Hello", "sub", False), ("Text", "function", True), ("Size", "property get", False),
        ("Size", "property let", False), ("Unused", "sub", False)]


def test_unclosed():
    with pytest.raises(VBAError, match="no End Sub"):
        source.procedures("Sub A()\n")


def test_extract_takes_helpers_and_declarations():
    text = source.extract(MODULE, ["hello"])
    assert "Option Explicit" in text and "Function Text" in text
    assert "LIMIT" not in text and "Unused()" not in text and "Attribute" not in text      # Size uses LIMIT
    assert "Private Const LIMIT" in source.extract(MODULE, ["Size"])
    with pytest.raises(VBAError, match="not found: Nope"):
        source.extract(MODULE, ["Nope"])


def test_merge_of_an_extract_changes_nothing():
    assert source.merge(MODULE, source.extract(MODULE, ["Hello"])) == (MODULE, ["Text", "Hello"], [])


def test_merge_replaces_only_the_procedure_and_keeps_its_shortcut():
    text, replaced, added = source.merge(MODULE, 'Sub Hello()\n    Beep\nEnd Sub\n')
    assert (replaced, added) == (["Hello"], [])
    assert text == MODULE.replace(
        '    \' End Sub in a comment, and Unused in one\n    MsgBox Text("End Sub")\n', "    Beep\n")


def test_remove():
    text = ("Attribute VB_Name = \"M\"\nOption Explicit\n\n' about A\nSub A()\nEnd Sub\n\n' about B\nSub B()\nEnd Sub\n\n"
            "Property Get P()\nEnd Property\nProperty Let P(v)\nEnd Property\n")
    left, gone = source.remove(text, ["a", "P"])
    assert left == "Attribute VB_Name = \"M\"\nOption Explicit\n\n' about B\nSub B()\nEnd Sub\n" and gone == ["A", "P"]
    with pytest.raises(VBAError, match="not found: Nope"):
        source.remove(text, ["A", "Nope"])


DECLARED = '''Option Explicit
#If Mac Then
Private Const SEP = "/"
#End If
' how a match is kept
Private Type Match
    startPos As Long    ' End Type in a comment
End Type
Public Enum Color: Red = 1: End Enum
Dim a As Long, b(1 To 2, 3) As String
Private Declare PtrSafe Function Pause Lib "libc.dylib" (ByVal a As Long, ByVal b As Long) As Long
Const ONE = 1, TWO = 2
Private WithEvents app As Application

Sub Uses()
End Sub
'''


def test_declared():
    found = [(d.names, d.start, d.end) for d in source.declared(DECLARED)]
    assert found == [(("SEP",), 2, 3), (("Match",), 5, 8), (("Color",), 8, 9), (("a", "b"), 9, 10),
                     (("Pause",), 10, 11), (("ONE", "TWO"), 11, 12), (("app",), 12, 13)]
    assert source.names_in(DECLARED) >= {"uses", "match", "color", "pause", "two", "app"}
    with pytest.raises(VBAError, match="Match: no End Type"):
        source.declared("Type Match\n    a As Long\nSub A()\nEnd Sub\n")


def test_remove_declarations():
    left, gone = source.remove(DECLARED, ["match", "PAUSE", "b", "a", "Uses"])
    assert gone == ["Match", "a", "b", "Pause", "Uses"]
    assert left == ('Option Explicit\n#If Mac Then\nPrivate Const SEP = "/"\n#End If\n'
                    "Public Enum Color: Red = 1: End Enum\nConst ONE = 1, TWO = 2\n"
                    "Private WithEvents app As Application\n")
    with pytest.raises(VBAError, match="declares ONE, TWO: remove them together"):
        source.remove(DECLARED, ["TWO"])


def test_extract_takes_only_the_declarations_its_procedures_use():
    text = ("Option Explicit\n#If Mac Then\nPrivate Const SEP = \"/\"\n#End If\nPrivate Const N = 2\n"
            "Private Type Pair\n    items(N) As Long\nEnd Type\nPrivate Const UNUSED = 1\n\n"
            "Sub UsesPair()\n    Dim p As Pair\nEnd Sub\n\nSub Plain()\n    Beep\nEnd Sub\n")
    # Pair, and N that Pair uses; Option and #If lines stay
    assert source.extract(text, ["UsesPair"]) == (
        "Option Explicit\n#If Mac Then\n#End If\nPrivate Const N = 2\nPrivate Type Pair\n    items(N) As Long\n"
        "End Type\n\nSub UsesPair()\n    Dim p As Pair\nEnd Sub\n")
    assert source.extract(text, ["Plain"]) == (
        "Option Explicit\n#If Mac Then\n#End If\n\nSub Plain()\n    Beep\nEnd Sub\n")
    # what extract leaves out stays in the file when its result is applied
    assert source.merge(text, source.extract(text, ["UsesPair"]))[0] == text


def test_extract_and_merge_carry_the_comments_above():
    text = "Option Explicit\n\n' says hi\n' twice\nSub Hi()\nEnd Sub\n"
    assert source.extract(text, ["Hi"]) == "Option Explicit\n\n' says hi\n' twice\nSub Hi()\nEnd Sub\n"
    # new comments replace the old ones; none keep them
    new, _, _ = source.merge(text, "' says hello\nSub Hi()\n    Beep\nEnd Sub\n")
    assert new == "Option Explicit\n\n' says hello\nSub Hi()\n    Beep\nEnd Sub\n"
    assert source.merge(text, "Sub Hi()\nEnd Sub\n")[0] == text
    # an added procedure brings its own
    new, _, added = source.merge(text, "Sub Hi()\nEnd Sub\n\n' new one\nSub Bye()\nEnd Sub\n")
    assert added == ["Bye"] and new.endswith("End Sub\n\n' new one\nSub Bye()\nEnd Sub\n")


def test_merge_adds_a_declaration_above_a_first_procedure_whose_comments_change():
    text = "' one\n' two\nSub A()\nEnd Sub\n"
    new, _, _ = source.merge(text, "Private Const N = 1\n\n' only one\nSub A()\nEnd Sub\n")
    assert new == "Private Const N = 1\n\n' only one\nSub A()\nEnd Sub\n"


def test_merge_adds():
    text, replaced, added = source.merge(MODULE, "Private Const MORE = 1\nSub Fresh()\nEnd Sub\n")
    assert (replaced, added) == ([], ["Fresh"])
    assert text.index("Const MORE") < text.index("' Says hello") < text.index("Sub Hello")
    assert text.endswith("Sub Unused(): End Sub\n\nSub Fresh()\nEnd Sub\n")
    assert [p.name for p in source.procedures(text)][-1] == "Fresh"


@pytest.mark.parametrize("code, message", [
    ("Private Const LIMIT = 4\nSub A()\nEnd Sub", "declared differently"),
    ("#If Mac Then\nPrivate Const S = 1\n#End If\nSub A()\nEnd Sub", "VBA editor first"),
    ("Option Compare Text\nSub A()\nEnd Sub", "VBA editor first"),
    ("Private Type LIMIT\n    a As Long\nEnd Type\nSub A()\nEnd Sub", "declared differently"),
    ("Sub A()\nEnd Sub\nSub a()\nEnd Sub", "twice"),
    ("' nothing", "no procedure"),
])
def test_merge_refuses(code, message):
    with pytest.raises(VBAError, match=message):
        source.merge(MODULE, code)


def test_merge_adds_a_type_whole_and_keeps_one_that_is_there():
    target = "Option Explicit\nPrivate Type Pair\n    a As Long ' first\nEnd Type\n\nSub A()\nEnd Sub\n"
    new = ("Private Enum Color\n    Red = 1\nEnd Enum\nPrivate Type Pair\n    a   As Long\nEnd Type\n"
           "Sub B()\n    Dim c As Color\nEnd Sub\n")
    text, _, added = source.merge(target, new)
    # Color is new, so it comes whole; Pair is the same code, its comment and spacing aside
    assert added == ["B"] and text == ("Option Explicit\nPrivate Type Pair\n    a As Long ' first\nEnd Type\n\n"
                                       "Private Enum Color\n    Red = 1\nEnd Enum\n\nSub A()\nEnd Sub\n\n"
                                       "Sub B()\n    Dim c As Color\nEnd Sub\n")
    with pytest.raises(VBAError, match="already declared differently: Private Type Pair"):
        source.merge(target, "Private Type Pair\n    b As Long\nEnd Type\nSub B()\nEnd Sub\n")


def test_declarations_that_share_a_line():
    text = 'Const A = 1: Const B = "x:y"\nPrivate C As Long\nSub S()\nEnd Sub\n'
    assert [d.names for d in source.declared(text)] == [("A", "B"), ("C",)]
    with pytest.raises(VBAError, match="declares A, B: remove them together"):
        source.remove(text, ["A"])
    assert source.remove(text, ["a", "b"])[0] == "Private C As Long\nSub S()\nEnd Sub\n"


@pytest.mark.parametrize("name, auto", [
    ("AutoOpen", True), ("Auto_Open", True), ("AutoExec", True), ("Document_Open", True),
    ("Workbook_BeforeClose", True), ("AutoFit", False), ("OpenAll", False)])
def test_auto(name, auto):
    assert bool(source.AUTO.match(name)) == auto
