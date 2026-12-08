' RECONSTRUCTED VBA IMPLEMENTATION
' Purpose:
' - Group rows by Job Req ID + Candidate Name
' - Keep the row with the highest Offer Version
' - If Offer Version ties, keep the later row
' - Back up the source sheet before making changes
' - Remove older offer rows
' - If Current Compensation (Annual) is blank on the kept row,
'   carry forward the first nonblank value found in that candidate group
'
' IMPORTANT:
' Test on a COPY first. This code expects headers in row 1.
' Header names must include:
'   Job Req ID
'   Candidate Name
'   Offer Version
' Optional:
'   Current Compensation (Annual)

Option Explicit

Public Sub CleanSuccessFactorsOffers()

    Dim ws As Worksheet, backupWs As Worksheet
    Dim headerRow As Long, lastRow As Long, lastCol As Long
    Dim reqCol As Long, candidateCol As Long, versionCol As Long, compCol As Long
    Dim keepRow As Object, compValue As Object
    Dim r As Long, key As String, currentVersion As Double
    Dim existingVersion As Double, keepThisRow As Boolean
    Dim rowsToDelete As Object, k As Variant
    Dim backupName As String, stamp As String
    Dim oldCalc As XlCalculation

    On Error GoTo CleanFail

    Set ws = ActiveSheet
    headerRow = 1

    reqCol = FindHeaderColumn(ws, headerRow, Array("Job Req ID", "Job Requisition ID", "Requisition ID"))
    candidateCol = FindHeaderColumn(ws, headerRow, Array("Candidate Name", "Candidate"))
    versionCol = FindHeaderColumn(ws, headerRow, Array("Offer Version", "Offer Version Number", "Version"))
    compCol = FindHeaderColumn(ws, headerRow, Array("Current Compensation (Annual)", "Current Compensation Annual", "Current Annual Compensation"))

    If reqCol = 0 Or candidateCol = 0 Or versionCol = 0 Then
        MsgBox "Required headers not found. Check row 1 for Job Req ID, Candidate Name and Offer Version.", vbExclamation
        Exit Sub
    End If

    lastRow = ws.Cells(ws.Rows.Count, reqCol).End(xlUp).Row
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    If lastRow <= headerRow Then
        MsgBox "No offer records found below the header row.", vbInformation
        Exit Sub
    End If

    ' Create a backup copy before changing any data.
    stamp = Format(Now, "yyyymmdd_hhnnss")
    backupName = Left("Backup_" & stamp, 31)
    ws.Copy After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
    Set backupWs = ActiveSheet
    backupWs.Name = backupName
    ws.Activate

    Set keepRow = CreateObject("Scripting.Dictionary")
    Set compValue = CreateObject("Scripting.Dictionary")
    Set rowsToDelete = CreateObject("Scripting.Dictionary")

    ' First pass: determine the row to retain for each requisition/candidate.
    For r = headerRow + 1 To lastRow
        key = Trim(CStr(ws.Cells(r, reqCol).Value)) & "|" & Trim(CStr(ws.Cells(r, candidateCol).Value))

        If key <> "|" Then
            currentVersion = VersionAsNumber(ws.Cells(r, versionCol).Value)

            If compCol > 0 Then
                If Len(Trim(CStr(ws.Cells(r, compCol).Value))) > 0 Then
                    If Not compValue.Exists(key) Then compValue.Add key, ws.Cells(r, compCol).Value
                End If
            End If

            If Not keepRow.Exists(key) Then
                keepRow.Add key, r
            Else
                existingVersion = VersionAsNumber(ws.Cells(CLng(keepRow(key)), versionCol).Value)
                If currentVersion >= existingVersion Then keepRow(key) = r
            End If
        End If
    Next r

    ' Second pass: identify older rows and carry compensation into retained rows if blank.
    For r = headerRow + 1 To lastRow
        key = Trim(CStr(ws.Cells(r, reqCol).Value)) & "|" & Trim(CStr(ws.Cells(r, candidateCol).Value))

        If key <> "|" And keepRow.Exists(key) Then
            If r <> CLng(keepRow(key)) Then
                rowsToDelete(CStr(r)) = True
            ElseIf compCol > 0 Then
                If Len(Trim(CStr(ws.Cells(r, compCol).Value))) = 0 And compValue.Exists(key) Then
                    ws.Cells(r, compCol).Value = compValue(key)
                End If
            End If
        End If
    Next r

    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Delete from bottom to top so row numbers remain valid.
    For r = lastRow To headerRow + 1 Step -1
        If rowsToDelete.Exists(CStr(r)) Then ws.Rows(r).Delete
    Next r

    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox rowsToDelete.Count & " older offer row(s) removed." & vbCrLf & _
           "Backup created: " & backupName, vbInformation
    Exit Sub

CleanFail:
    On Error Resume Next
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Macro stopped: " & Err.Description & vbCrLf & _
           "Check the backup sheet before trying again.", vbCritical
End Sub

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal aliases As Variant) As Long
    Dim lastCol As Long, c As Long, a As Variant, cellText As String
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        cellText = LCase(Trim(CStr(ws.Cells(headerRow, c).Value)))
        For Each a In aliases
            If cellText = LCase(Trim(CStr(a))) Then
                FindHeaderColumn = c
                Exit Function
            End If
        Next a
    Next c
    FindHeaderColumn = 0
End Function

Private Function VersionAsNumber(ByVal v As Variant) As Double
    Dim s As String, i As Long, ch As String, numericPart As String
    If IsNumeric(v) Then
        VersionAsNumber = CDbl(v)
        Exit Function
    End If

    s = Trim(CStr(v))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Then numericPart = numericPart & ch
    Next i

    If Len(numericPart) > 0 And IsNumeric(numericPart) Then
        VersionAsNumber = CDbl(numericPart)
    Else
        VersionAsNumber = 0
    End If
End Function
