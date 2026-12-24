Option Explicit
Private Sub Workbook_Open()
    'Fit the illustrated menu to this workbook window.
    On Error Resume Next
    Dim view As Window, fit As Double, fitHeight As Double
    Set view = ThisWorkbook.Windows(1)
    If view.ActiveSheet.Name <> "HELL STATION" Then Exit Sub
    fit = view.UsableWidth / 1296#
    fitHeight = view.UsableHeight / 648#
    If fitHeight < fit Then fit = fitHeight
    If fit > 0.25 And fit < 2.5 Then view.Zoom = Int(fit * 99)
End Sub
