Attribute VB_Name = "SubCustomise"
Option Explicit

' =============================================================================
' MODULE: SubCustomise
' Purpose: The Customise button: size, font, line spacing and blue to black for each
'          part of the document, chosen in one form (CustomiseForm) and undone in one step.
' =============================================================================

Public Sub DocCustomise()

    Dim dlg As CustomiseForm
    Dim titles As Variant, notes As Variant
    Dim part As Long
    Dim problem As String

    titles = Array("Body", "Headers and footers", "Footnotes", "Text boxes")
    notes = Array("Including tables", "", "And endnotes", "")

    Set dlg = New CustomiseForm
    For part = PART_BODY To PART_BOXES
        dlg.AddRow part, CStr(titles(part)), CStr(notes(part)), HasText(PartStories(part))
        dlg.Row(part).Saved = GetPref("Customise" & part, "")
    Next part
    dlg.Show

    If dlg.Confirmed Then
        On Error GoTo CleanUp
        Application.ScreenUpdating = False
        Application.UndoRecord.StartCustomRecord "Customise document"
        For part = PART_BODY To PART_BOXES
            SavePref "Customise" & part, dlg.Row(part).Saved
            If dlg.Row(part).HasChoice Then
                Application.StatusBar = "Customise: " & LCase$(titles(part)) & "... please wait"
                DoEvents
                ApplyRow PartStories(part), dlg.Row(part)
            End If
        Next part
    End If

CleanUp:
    If Err.Number <> 0 Then problem = Err.Description
    Unload dlg
    If Application.UndoRecord.IsRecordingCustomRecord Then Application.UndoRecord.EndCustomRecord
    Application.StatusBar = ""
    Application.ScreenUpdating = True
    If Len(problem) > 0 Then MsgBox "Stopped: " & problem & vbCrLf & "Ctrl+Z undoes what was done.", vbExclamation, "Customise"

End Sub

Private Sub ApplyRow(stories As Collection, choice As FormatRow)

    Dim story As Variant
    Dim themeBlue(0 To 15) As Boolean

    If choice.BlueToBlack Then LoadThemeBlues ActiveDocument, themeBlue

    For Each story In stories
        If Len(choice.FontName) > 0 Then story.Font.Name = choice.FontName
        If choice.SizeDelta <> 0 Then StepFontSize story, choice.SizeDelta, 0
        Select Case choice.Spacing
            Case 1
                story.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
            Case 2
                story.ParagraphFormat.LineSpacingRule = wdLineSpaceMultiple
                story.ParagraphFormat.LineSpacing = LinesToPoints(1.15)
            Case 3
                story.ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
        End Select
        If choice.BlueToBlack Then BlueToBlackInRange story, themeBlue
    Next story

End Sub

' An empty header or text box holds only its paragraph mark
Private Function HasText(stories As Collection) As Boolean
    Dim story As Variant
    For Each story In stories
        If Len(story.Text) > 1 Then
            HasText = True
            Exit Function
        End If
    Next story
End Function
