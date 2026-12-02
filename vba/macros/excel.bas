' A range as lines of tab-separated cells. The first line gives its address and size.
' address: such as "A1:D20" or "Sheet2!B2:C9"; "" for the used range of the active sheet.
' what: "text" as shown (also #### when too narrow), "value", or "formula" (the value where there is none).
' At most 5000 cells, from the top left.
Public Function VBAReadRange(Optional ByVal address As String = "", Optional ByVal what As String = "text") As String
    Dim r As Range
    Dim c As Range
    Dim rows As Long
    Dim cols As Long
    Dim i As Long
    Dim j As Long
    Dim rowText As String
    Dim cell As String
    Dim out As String
    what = LCase(what)
    If what <> "text" And what <> "value" And what <> "formula" Then Err.Raise 5, , "what: text, value or formula"
    If address = "" Then
        Set r = ActiveSheet.UsedRange
    ElseIf InStr(address, "!") > 0 Then
        Set r = Application.Range(address)
    Else
        Set r = ActiveSheet.Range(address)
    End If
    Set r = r.Areas(1)
    cols = r.Columns.Count
    rows = r.Rows.Count
    out = r.Worksheet.Name & "!" & r.Address(False, False) & vbTab & rows & " rows" & vbTab & cols & " columns"
    ' as Double: a whole sheet has more cells than a Long holds
    If CDbl(rows) * cols > 5000 Then
        If cols > 5000 Then
            cols = 5000
            out = out & vbTab & "first " & cols & " columns"
        End If
        If rows > 5000 \ cols Then
            rows = 5000 \ cols
            out = out & vbTab & "first " & rows & " rows"
        End If
    End If
    For i = 1 To rows
        rowText = ""
        For j = 1 To cols
            Set c = r.Cells(i, j)
            If what = "formula" Then
                cell = c.Formula
            ElseIf what = "value" And Not IsError(c.Value) Then
                cell = CStr(c.Value)
            Else
                cell = c.Text
            End If
            If j > 1 Then rowText = rowText & vbTab
            rowText = rowText & VBALibExcelClean(cell)
        Next j
        out = out & vbLf & rowText
    Next i
    VBAReadRange = out
End Function

Private Function VBALibExcelClean(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    VBALibExcelClean = Replace(s, vbTab, " ")
End Function
