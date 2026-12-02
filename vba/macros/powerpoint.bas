' Slide text as lines of tab-separated fields: slide number, where, text.
' where is a shape name, "Group/Shape" inside a group, "Table[row,column]" for a cell, or "notes".
' first and last are slide numbers, last "" for the end. The first line says which slides, and of how many.
Public Function VBAReadSlides(Optional ByVal first As String = "1", Optional ByVal last As String = "") As String
    Dim pres As Presentation
    Dim sld As Slide
    Dim shp As Shape
    Dim total As Long
    Dim a As Long
    Dim b As Long
    Dim i As Long
    Dim out As String
    Set pres = ActivePresentation
    total = pres.Slides.Count
    a = CLng(first)
    b = total
    If last <> "" Then b = CLng(last)
    If a < 1 Then a = 1
    If b > total Then b = total
    If a > b Then
        VBAReadSlides = "slides none of " & total
        Exit Function
    End If
    out = "slides " & a & "-" & b & " of " & total
    For i = a To b
        Set sld = pres.Slides(i)
        For Each shp In sld.Shapes
            out = out & VBALibPptShape(i, shp, "")
        Next shp
        For Each shp In sld.NotesPage.Shapes
            If VBALibPptIsNotes(shp) Then out = out & VBALibPptLine(i, "notes", VBALibPptText(shp))
        Next shp
    Next i
    VBAReadSlides = out
End Function

Private Function VBALibPptShape(ByVal i As Long, shp As Shape, ByVal prefix As String) As String
    Dim out As String
    Dim child As Shape
    Dim r As Long
    Dim c As Long
    If shp.Type = msoGroup Then
        For Each child In shp.GroupItems
            out = out & VBALibPptShape(i, child, prefix & shp.Name & "/")
        Next child
    ElseIf shp.HasTable Then
        For r = 1 To shp.Table.Rows.Count
            For c = 1 To shp.Table.Columns.Count
                out = out & VBALibPptLine(i, prefix & shp.Name & "[" & r & "," & c & "]", _
                    VBALibPptText(shp.Table.Cell(r, c).Shape))
            Next c
        Next r
    Else
        out = VBALibPptLine(i, prefix & shp.Name, VBALibPptText(shp))
    End If
    VBALibPptShape = out
End Function

Private Function VBALibPptIsNotes(shp As Shape) As Boolean
    On Error Resume Next
    VBALibPptIsNotes = (shp.PlaceholderFormat.Type = ppPlaceholderBody)
End Function

Private Function VBALibPptText(shp As Shape) As String
    On Error Resume Next
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then VBALibPptText = shp.TextFrame.TextRange.Text
    End If
End Function

Private Function VBALibPptLine(ByVal i As Long, ByVal where As String, ByVal s As String) As String
    If s = "" Then Exit Function
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(11), " ")
    s = Replace(s, vbTab, " ")
    VBALibPptLine = vbLf & i & vbTab & where & vbTab & s
End Function
