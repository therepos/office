Attribute VB_Name = "PackRibbon"
' Ribbon callback of this pack: runs the macro named in the button's tag, in this pack's own file
Public Sub RunByName(control As IRibbonControl)
    Dim macro As String
    macro = control.Tag
    If Len(macro) = 0 Then macro = control.ID
    If ActiveWorkbook Is Nothing Then
        MsgBox "Open a workbook first. In Protected View, click Enable Editing.", vbExclamation, "EY Retain"
        Exit Sub
    End If
    On Error GoTo errh
    Application.Run "'" & ThisWorkbook.Name & "'!" & macro
    Exit Sub
errh:
    Application.ScreenUpdating = True
    MsgBox "Could not finish " & macro & ":" & vbCrLf & Err.Description, vbExclamation, "EY Retain"
End Sub
