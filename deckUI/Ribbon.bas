Public Ribbon As IRibbonUI

Public Sub RibbonOnLoad(r As IRibbonUI)
    Set Ribbon = r
End Sub

' Runs the macro named in the button's tag, and shows what went wrong when it stops
Public Sub RunByName(control As IRibbonControl)
    Dim macro As String
    macro = control.Tag
    If Len(macro) = 0 Then macro = control.Id
    If ConvertIsRunning() Then
        MsgBox "US to UK is still running. Please wait for its final message.", vbInformation, "DeckUI"
        Exit Sub
    End If
    If Presentations.Count = 0 Or Windows.Count = 0 Then
        MsgBox "Open a presentation first. In Protected View, click Enable Editing.", vbExclamation, "DeckUI"
        Exit Sub
    End If
    On Error GoTo errh
    Application.Run macro
    Exit Sub
errh:
    MsgBox "Could not finish " & macro & ":" & vbCrLf & Err.Description, vbExclamation, "DeckUI"
End Sub
