' Paragraphs as lines of tab-separated fields: number, style, list label, "table" or "", text.
' first and last are paragraph numbers, last "" for the end. first "selection" reads the selected paragraphs.
' At most 500 paragraphs. The first line says which ones, and of how many.
Public Function VBAReadText(Optional ByVal first As String = "1", Optional ByVal last As String = "") As String
    Dim doc As Document
    Dim p As Paragraph
    Dim st As Style
    Dim total As Long
    Dim a As Long
    Dim b As Long
    Dim i As Long
    Dim styleName As String
    Dim label As String
    Dim inTable As String
    Dim out As String
    Set doc = ActiveDocument
    total = doc.Paragraphs.Count
    If LCase(first) = "selection" Then
        a = doc.Range(0, Selection.Range.Start).Paragraphs.Count
        b = doc.Range(0, Selection.Range.End).Paragraphs.Count
    Else
        a = CLng(first)
        b = total
        If last <> "" Then b = CLng(last)
    End If
    If a < 1 Then a = 1
    If b > total Then b = total
    If b - a + 1 > 500 Then b = a + 499
    If a > b Then
        VBAReadText = "paragraphs none of " & total
        Exit Function
    End If
    out = "paragraphs " & a & "-" & b & " of " & total
    i = a
    For Each p In doc.Range(doc.Paragraphs(a).Range.Start, doc.Paragraphs(b).Range.End).Paragraphs
        styleName = ""
        label = ""
        inTable = ""
        On Error Resume Next
        Set st = p.Style
        styleName = st.NameLocal
        label = p.Range.ListFormat.ListString
        ' a bullet is a private-use character of its symbol font
        If Len(label) = 1 Then If (AscW(label) And &HFFFF&) >= &HE000& Then label = ChrW(8226)
        If p.Range.Information(wdWithInTable) Then inTable = "table"
        On Error GoTo 0
        out = out & vbLf & i & vbTab & styleName & vbTab & VBALibWordClean(label) & vbTab & inTable & vbTab & VBALibWordClean(p.Range.Text)
        i = i + 1
        If i > b Then Exit For
    Next p
    VBAReadText = out
End Function

' Replace text everywhere: the body, headers, footers, footnotes, endnotes, comments and text boxes.
' matchCase, wholeWord and wildcards are "true" or "false", as in Word's Find and Replace.
' Returns how many were replaced. With Track Changes on, each one is a tracked change.
Public Function VBAReplaceAll(ByVal findText As String, ByVal replaceText As String, Optional ByVal matchCase As String = "false", _
        Optional ByVal wholeWord As String = "false", Optional ByVal wildcards As String = "false") As String
    Dim doc As Document
    Dim story As Range
    Dim shp As Shape
    Dim n As Long
    Dim junk As Long
    If findText = "" Then Err.Raise 5, , "findText is empty"
    Set doc = ActiveDocument
    ' Word lists every header and footer story only once one of them has been asked for
    junk = doc.Sections(1).Headers(1).Range.StoryType
    For Each story In doc.StoryRanges
        Do While Not story Is Nothing
            n = n + VBALibWordReplaceIn(story, findText, replaceText, matchCase, wholeWord, wildcards)
            Select Case story.StoryType
                Case wdEvenPagesHeaderStory, wdPrimaryHeaderStory, wdEvenPagesFooterStory, _
                        wdPrimaryFooterStory, wdFirstPageHeaderStory, wdFirstPageFooterStory
                    If story.ShapeRange.Count > 0 Then
                        For Each shp In story.ShapeRange
                            If VBALibWordHasText(shp) Then
                                n = n + VBALibWordReplaceIn(shp.TextFrame.TextRange, findText, replaceText, matchCase, wholeWord, wildcards)
                            End If
                        Next shp
                    End If
            End Select
            Set story = story.NextStoryRange
        Loop
    Next story
    VBAReplaceAll = CStr(n)
End Function

Private Function VBALibWordHasText(shp As Shape) As Boolean
    On Error Resume Next
    VBALibWordHasText = shp.TextFrame.HasText
End Function

Private Function VBALibWordReplaceIn(ByVal story As Range, ByVal findText As String, ByVal replaceText As String, _
        ByVal matchCase As String, ByVal wholeWord As String, ByVal wildcards As String) As Long
    Dim r As Range
    Dim n As Long
    ' count first: Replace All does not say how many
    Set r = story.Duplicate
    VBALibWordFind r, findText, replaceText, matchCase, wholeWord, wildcards
    Do While r.Find.Execute
        n = n + 1
        If n >= 100000 Or r.End >= story.End Then Exit Do
        r.Collapse wdCollapseEnd
    Loop
    If n > 0 Then
        Set r = story.Duplicate
        VBALibWordFind r, findText, replaceText, matchCase, wholeWord, wildcards
        r.Find.Execute Replace:=wdReplaceAll
    End If
    VBALibWordReplaceIn = n
End Function

Private Sub VBALibWordFind(r As Range, ByVal findText As String, ByVal replaceText As String, _
        ByVal matchCase As String, ByVal wholeWord As String, ByVal wildcards As String)
    With r.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = findText
        .Replacement.Text = replaceText
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = (LCase(matchCase) = "true")
        .MatchWholeWord = (LCase(wholeWord) = "true")
        .MatchWildcards = (LCase(wildcards) = "true")
    End With
End Sub

Private Function VBALibWordClean(ByVal s As String) As String
    s = Replace(s, vbCr & Chr(7), "")
    s = Replace(s, Chr(7), "")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(11), " ")
    s = Replace(s, vbTab, " ")
    VBALibWordClean = RTrim(s)
End Function
