Attribute VB_Name = "SubCustomise"
Option Explicit

' =============================================================================
' MODULE: SubCustomise
' Purpose: The Apply Format button. DocCustomise sets the format of the document in a
'          form (CustomiseForm); DocApplyFormat corrects the document to it, as often as
'          needed. Only what is out of format changes, in one undo step.
'
' The format is one text, kept with the other preferences: "size|font|spacing" for each
' ROW_ below, then "sizes|fonts|spacings|no gaps|table margins" with 1 for ticked, all
' with ";" between them. An empty setting is kept as it is in the document.
' =============================================================================

Private Const ROW_HEADINGS As Long = 0
Private Const ROW_BODY As Long = 1
Private Const ROW_TABLES As Long = 2
Private Const ROW_HEADERS As Long = 3
Private Const ROW_NOTES As Long = 4
Private Const ROW_BOXES As Long = 5
Private Const ROW_TICKS As Long = 6

Private Const EMPTY_FORMAT As String = "||;||;||;||;||;||;1|1|1|0|0"
Private Const TITLE As String = "Apply Format"

' Text this big that is not a heading is a cover title: it keeps its size
Private Const COVER_SIZE As Single = 18
Private Const KIND_COVER As Long = -1
Private Const KIND_TEXT As Long = 0             ' 1 to 3 are the heading levels

Private m_size(0 To 5) As String                ' the format that is being applied
Private m_font(0 To 5) As String
Private m_gap(0 To 5) As Single
Private m_noGaps As Boolean
Private m_margins As Boolean

Private m_busy As Boolean
Private m_places As Long                        ' pieces of text and tables corrected
Private m_unsure As Boolean                     ' a font was set that Word still calls mixed
Private m_length As Double
Private m_shown As Single                       ' when the progress was last shown

Public Function FormatIsRunning() As Boolean
    FormatIsRunning = m_busy
End Function

' The Apply Format button: the saved format. The form opens when there is none yet.
Public Sub DocApplyFormat()
    Dim wanted As String

    wanted = SavedFormat()
    If LoadFormat(wanted) Then
        ApplyFormat
    Else
        DocCustomise
    End If
End Sub

Public Sub DocCustomise()

    Dim dlg As CustomiseForm
    Dim wanted As String
    Dim chosen As Boolean

    Set dlg = New CustomiseForm
    dlg.Choices = SavedFormat()
    dlg.Show
    chosen = dlg.Confirmed
    If chosen Then
        wanted = dlg.Choices
        If dlg.ToSave Then SavePref "Format", wanted
    End If
    Unload dlg
    Set dlg = Nothing

    If Not chosen Then Exit Sub
    If LoadFormat(wanted) Then
        ApplyFormat
    Else
        MsgBox "Everything is set to Keep, so nothing was changed.", vbInformation, TITLE
    End If

End Sub

Private Function SavedFormat() As String
    SavedFormat = GetPref("Format", EMPTY_FORMAT)
    If Not (SavedFormat Like "*|*|*;*|*|*;*|*|*;*|*|*;*|*|*;*|*|*;#|#|#|#|#") Then SavedFormat = EMPTY_FORMAT
End Function

' Reads the text into the variables at the top; False when there is nothing in it to change
Private Function LoadFormat(wanted As String) As Boolean
    Dim parts As Variant, ticks As Variant, v As Variant
    Dim i As Long

    parts = Split(wanted, ";")
    ticks = Split(parts(ROW_TICKS), "|")
    m_noGaps = (ticks(3) = "1")
    m_margins = (ticks(4) = "1")
    LoadFormat = m_noGaps Or m_margins
    For i = ROW_HEADINGS To ROW_BOXES
        v = Split(parts(i), "|")
        m_size(i) = IIf(ticks(0) = "1", v(0), "")
        m_font(i) = IIf(ticks(1) = "1", v(1), "")
        m_gap(i) = IIf(ticks(2) = "1", Val(v(2)), 0)
        If Len(m_size(i)) > 0 Or Len(m_font(i)) > 0 Or m_gap(i) > 0 Then LoadFormat = True
    Next i
End Function


' ===== APPLY =================================================================

Private Sub ApplyFormat()

    Dim problem As String
    Dim story As Variant
    Dim row As Long
    Dim hadStatusBar As Boolean

    If m_busy Then Exit Sub                     ' pressed again while it runs
    m_busy = True
    m_places = 0
    m_unsure = False
    m_shown = -1
    On Error GoTo CleanUp
    hadStatusBar = Application.DisplayStatusBar
    If Not hadStatusBar Then Application.DisplayStatusBar = True
    Application.ScreenUpdating = False
    Application.UndoRecord.StartCustomRecord TITLE
    System.Cursor = wdCursorWait
    m_length = ActiveDocument.Content.End
    ShowProgress 0

    FormatBody
    For row = ROW_HEADERS To ROW_BOXES
        For Each story In PartStories(Choose(row - ROW_TABLES, PART_HEADERS, PART_NOTES, PART_BOXES))
            FormatText story, row
            ShowProgress m_length
        Next story
    Next row

CleanUp:
    If Err.Number <> 0 Then problem = Err.Description
    m_busy = False
    If Application.UndoRecord.IsRecordingCustomRecord Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True
    Application.StatusBar = ""
    System.Cursor = wdCursorNormal
    If Not hadStatusBar Then Application.DisplayStatusBar = False

    If Len(problem) > 0 Then
        MsgBox "Stopped: " & problem & vbCrLf & "Ctrl+Z undoes what was done.", vbExclamation, TITLE
    ElseIf m_places > 0 Then
        MsgBox m_places & IIf(m_places = 1, " place", " places") & " corrected. Ctrl+Z to undo.", vbInformation, TITLE
    ElseIf m_unsure Then
        MsgBox "Format applied. Ctrl+Z to undo.", vbInformation, TITLE
    Else
        MsgBox "Already in format, nothing to correct.", vbInformation, TITLE
    End If

End Sub

' The tables, and the text before, between and after them
Private Sub FormatBody()

    Dim tbl As Table
    Dim pos As Long

    For Each tbl In ActiveDocument.Tables
        If tbl.Range.Start > pos Then FormatText ActiveDocument.Range(pos, tbl.Range.Start), ROW_BODY
        pos = tbl.Range.End
        FormatText tbl.Range, ROW_TABLES
        If m_margins Then
            If SetTableMargins(tbl) Then m_places = m_places + 1
        End If
        ShowProgress pos
    Next tbl
    If ActiveDocument.Content.End > pos Then FormatText ActiveDocument.Range(pos, ActiveDocument.Content.End), ROW_BODY

End Sub

' One stretch of text. In one go when it is all ordinary text, or else its headings and cover
' titles apart from the rest.
Private Sub FormatText(ByVal rng As Range, ByVal row As Long)

    Dim para As Paragraph
    Dim run As Range
    Dim kind As Long, runKind As Long
    Dim special As Boolean

    If rng.ParagraphFormat.OutlineLevel <> wdOutlineLevelBodyText Then
        special = True
    ElseIf Len(m_size(row)) > 0 Then
        special = (rng.Font.Size >= COVER_SIZE)         ' also when the sizes are mixed (wdUndefined)
    End If

    ' Outside the plain body text there can be table cells: a range over some cells of two rows takes in
    ' both rows, so there the paragraphs go one by one, and only when one of them is special
    If special And row <> ROW_BODY Then
        special = False
        For Each para In rng.Paragraphs
            If KindOf(para) <> KIND_TEXT Then
                special = True
                Exit For
            End If
        Next para
    End If
    If Not special Then
        FormatRange rng, row, KIND_TEXT
        Exit Sub
    End If

    For Each para In rng.Paragraphs
        kind = KindOf(para)
        If run Is Nothing Then
            Set run = para.Range
        ElseIf kind = runKind And row = ROW_BODY Then
            run.End = para.Range.End
        Else
            FormatRange run, row, runKind
            Set run = para.Range
            If row = ROW_BODY Then ShowProgress run.Start
        End If
        runKind = kind
    Next para
    If Not run Is Nothing Then FormatRange run, row, runKind

End Sub

Private Function KindOf(para As Paragraph) As Long
    Dim size As Single

    If para.OutlineLevel <> wdOutlineLevelBodyText Then
        KindOf = para.OutlineLevel
        If KindOf > 3 Then KindOf = 3
    Else
        size = para.Range.Font.Size
        If size >= COVER_SIZE And size <> wdUndefined Then KindOf = KIND_COVER
    End If
End Function

' Sets what is out of format in text of one kind
Private Sub FormatRange(ByVal rng As Range, ByVal row As Long, ByVal kind As Long)

    Dim size As Single
    Dim before As String
    Dim changed As Boolean

    If kind > 0 Then row = ROW_HEADINGS
    If kind > 0 And Len(m_size(row)) > 0 Then
        size = Val(Split(m_size(row), "/")(kind - 1))
    ElseIf kind = KIND_TEXT Then
        size = Val(m_size(row))
    End If

    If Len(m_font(row)) > 0 Then
        before = rng.Font.Name
        If before <> m_font(row) Then
            rng.Font.Name = m_font(row)
            ' A symbol in the text keeps its own font, so Word can go on calling the font mixed
            If rng.Font.Name <> before Then changed = True Else m_unsure = True
        End If
    End If
    If size > 0 Then
        If rng.Font.Size <> size Then
            rng.Font.Size = size
            changed = True
        End If
    End If
    If m_gap(row) > 0 Then
        If SetSpacing(rng.ParagraphFormat, m_gap(row)) Then changed = True
    End If
    If m_noGaps Then
        If RemoveGaps(rng.ParagraphFormat) Then changed = True
    End If
    If changed Then m_places = m_places + 1

End Sub

' lines: 1, 1.15 or 1.5. True when the spacing was different.
Private Function SetSpacing(pf As ParagraphFormat, ByVal lines As Single) As Boolean
    Select Case lines
        Case 1
            SetSpacing = (pf.LineSpacingRule <> wdLineSpaceSingle)
            If SetSpacing Then pf.LineSpacingRule = wdLineSpaceSingle
        Case 1.5
            SetSpacing = (pf.LineSpacingRule <> wdLineSpace1pt5)
            If SetSpacing Then pf.LineSpacingRule = wdLineSpace1pt5
        Case Else
            SetSpacing = (pf.LineSpacingRule <> wdLineSpaceMultiple)
            If Not SetSpacing Then SetSpacing = (Abs(pf.LineSpacing - LinesToPoints(lines)) > 0.1)
            If SetSpacing Then
                pf.LineSpacingRule = wdLineSpaceMultiple
                pf.LineSpacing = LinesToPoints(lines)
            End If
    End Select
End Function

' The share done, on the status bar, at most twice a second. DoEvents keeps Windows from
' calling Word "Not Responding".
Private Sub ShowProgress(ByVal position As Double)
    If m_shown >= 0 And Abs(Timer - m_shown) < 0.5 Then Exit Sub
    m_shown = Timer
    Application.StatusBar = "Applying your format... " & Format$(position / m_length, "0%") & " - please wait"
    DoEvents
End Sub
