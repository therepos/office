Attribute VB_Name = "PackRibbon"
' Ribbon callback of this pack: runs the macro named in the button's tag, in this pack's own file
Public Sub RunByName(control As IRibbonControl)
    Dim macro As String
    macro = control.Tag
    If Len(macro) = 0 Then macro = control.ID
    On Error GoTo errh
    Application.Run "'" & ThisWorkbook.Name & "'!" & macro
    Exit Sub
errh:
    MsgBox "Macro not found: " & macro, vbExclamation
End Sub
