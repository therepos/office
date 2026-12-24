Public Ribbon As IRibbonUI

Public Sub RibbonOnLoad(r As IRibbonUI)
    Set Ribbon = r
End Sub

' Runs the macro named in the button's tag. Whatever happens in it, the screen, the status bar
' and the undo record are back to normal afterwards.
Public Sub RunByName(control As IRibbonControl)
    Dim macro As String
    Dim problem As String

    macro = control.Tag
    If Len(macro) = 0 Then macro = control.ID
    If ConvertIsRunning() Or FormatIsRunning() Then
        MsgBox "WordUI is still working on the document. Please wait for its final message.", vbInformation, "WordUI"
        Exit Sub
    End If
    If Documents.Count = 0 Then
        MsgBox "Open a document first. In Protected View, click Enable Editing.", vbExclamation, "WordUI"
        Exit Sub
    End If

    On Error GoTo errh
    Application.Run macro
finish:
    On Error Resume Next
    If Application.UndoRecord.IsRecordingCustomRecord Then Application.UndoRecord.EndCustomRecord
    Application.StatusBar = ""
    Application.ScreenUpdating = True
    On Error GoTo 0
    If Len(problem) > 0 Then MsgBox "Could not finish " & macro & ":" & vbCrLf & problem, vbExclamation, "WordUI"
    Exit Sub
errh:
    problem = Err.Description
    If Len(problem) = 0 Then problem = "Error " & Err.Number
    Resume finish
End Sub
