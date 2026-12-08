' RECONSTRUCTED VBA UTILITY
' Purpose:
' - Compare complete rows across columns A:Y
' - Highlight later occurrences of an identical row
' - Does NOT delete rows
'
' Assumptions:
' - Headers are in row 1
' - Data begins in row 2
' - The active sheet is the sheet to check
'
' Test on a copy before using on business data.

Option Explicit

Public Sub FindDuplicateRows_A_to_Y()

    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, c As Long
    Dim dict As Object
    Dim rowKey As String
    Dim duplicateCount As Long

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No data rows found.", vbInformation
        Exit Sub
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    ' Clear previous highlighting only in A:Y.
    ws.Range("A2:Y" & lastRow).Interior.Pattern = xlNone

    For r = 2 To lastRow
        rowKey = vbNullString

        For c = 1 To 25
            rowKey = rowKey & ChrW(30) & NormalizeCellValue(ws.Cells(r, c).Value)
        Next c

        If dict.Exists(rowKey) Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, 25)).Interior.Color = RGB(255, 235, 156)
            duplicateCount = duplicateCount + 1
        Else
            dict.Add rowKey, r
        End If
    Next r

    MsgBox duplicateCount & " duplicate row(s) highlighted across columns A:Y." & vbCrLf & _
           "No rows were deleted.", vbInformation
End Sub

Private Function NormalizeCellValue(ByVal v As Variant) As String
    If IsError(v) Then
        NormalizeCellValue = "#ERROR"
    ElseIf IsEmpty(v) Then
        NormalizeCellValue = "<BLANK>"
    Else
        NormalizeCellValue = Trim(CStr(v))
    End If
End Function
