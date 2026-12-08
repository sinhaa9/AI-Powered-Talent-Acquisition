' RECONSTRUCTED STARTER MACRO
' Purpose:
' - Copy Dashboard!A1:L16 as a picture
' - Create a PowerPoint presentation
' - Paste the dashboard image onto slide 1
'
' Uses late binding, so no PowerPoint reference needs to be added.
' Requires Microsoft PowerPoint installed.
' Test on a copy of your workbook.

Option Explicit

Public Sub ExportDashboardToPowerPoint()

    Dim ws As Worksheet
    Dim pptApp As Object
    Dim pptPres As Object
    Dim pptSlide As Object
    Dim pastedShape As Object

    On Error GoTo ExportFail

    Set ws = ThisWorkbook.Worksheets("Dashboard")

    ws.Range("A1:L16").CopyPicture Appearance:=xlScreen, Format:=xlPicture

    On Error Resume Next
    Set pptApp = GetObject(, "PowerPoint.Application")
    On Error GoTo ExportFail

    If pptApp Is Nothing Then
        Set pptApp = CreateObject("PowerPoint.Application")
    End If

    pptApp.Visible = True
    Set pptPres = pptApp.Presentations.Add
    Set pptSlide = pptPres.Slides.Add(1, 12) ' 12 = blank layout

    pptSlide.Shapes.Paste
    Set pastedShape = pptSlide.Shapes(pptSlide.Shapes.Count)

    ' Centre the pasted image on a standard widescreen slide.
    With pastedShape
        .LockAspectRatio = -1
        .Width = 900
        .Left = (pptPres.PageSetup.SlideWidth - .Width) / 2
        .Top = (pptPres.PageSetup.SlideHeight - .Height) / 2
    End With

    MsgBox "Dashboard exported to a new PowerPoint presentation.", vbInformation
    Exit Sub

ExportFail:
    MsgBox "Export failed: " & Err.Description, vbExclamation
End Sub
