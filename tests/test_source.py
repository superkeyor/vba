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
    assert "Private Const LIMIT" in text and "Function Text" in text
    assert "Unused()" not in text and "Attribute" not in text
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


def test_merge_adds():
    text, replaced, added = source.merge(MODULE, "Private Const MORE = 1\nSub Fresh()\nEnd Sub\n")
    assert (replaced, added) == ([], ["Fresh"])
    assert text.index("Const MORE") < text.index("' Says hello") < text.index("Sub Hello")
    assert text.endswith("Sub Unused(): End Sub\n\nSub Fresh()\nEnd Sub\n")
    assert [p.name for p in source.procedures(text)][-1] == "Fresh"


@pytest.mark.parametrize("code, message", [
    ("Private Const LIMIT = 4\nSub A()\nEnd Sub", "declared differently"),
    ("Type T\n    a As Long\nEnd Type\nSub A()\nEnd Sub", "VBA editor first"),
    ("Sub A()\nEnd Sub\nSub a()\nEnd Sub", "twice"),
    ("' nothing", "no procedure"),
])
def test_merge_refuses(code, message):
    with pytest.raises(VBAError, match=message):
        source.merge(MODULE, code)


@pytest.mark.parametrize("name, auto", [
    ("AutoOpen", True), ("Auto_Open", True), ("AutoExec", True), ("Document_Open", True),
    ("Workbook_BeforeClose", True), ("AutoFit", False), ("OpenAll", False)])
def test_auto(name, auto):
    assert bool(source.AUTO.match(name)) == auto
