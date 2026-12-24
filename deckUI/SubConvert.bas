Option Explicit

' ============================================================
' US to UK English Converter - DeckUI (PowerPoint)
' ============================================================
' The words are in module Spelling. Each text of the deck is
' read once, and PowerPoint searches only for the words that
' are in it, so the length of the list hardly matters.
' PowerPoint has no status bar for macros: the window follows
' the slide being converted instead.
' ============================================================

Private Const LARGE_DECK As Long = 60           ' slides

Private m_totalReplaced As Long
Private m_busy As Boolean
Private m_slide As Long                         ' the slide being converted
Private m_shown As Single                       ' when it was last shown

Public Function ConvertIsRunning() As Boolean
    ConvertIsRunning = m_busy
End Function

Public Sub ConvertUStoUK()

    Dim sld As Slide
    Dim shp As Shape
    Dim slideCount As Long
    Dim startSlide As Long
    Dim problem As String

    If m_busy Then Exit Sub                     ' pressed again while it runs
    m_totalReplaced = 0
    slideCount = ActivePresentation.Slides.Count

    If slideCount > LARGE_DECK Then
        If MsgBox("This deck has " & slideCount & " slides, so this can take a while." & vbCrLf & _
                  "PowerPoint shows the slide it is working on. Please leave it open until the final message.", _
                  vbOKCancel + vbInformation, "US to UK English") = vbCancel Then Exit Sub
    End If

    m_busy = True
    startSlide = CurrentSlide()
    On Error GoTo CleanUp
    m_shown = Timer

    For Each sld In ActivePresentation.Slides
        m_slide = sld.SlideIndex
        For Each shp In sld.Shapes
            ProcessShape shp
        Next shp
    Next sld

CleanUp:
    If Err.Number <> 0 Then problem = Err.Description
    ShowSlide startSlide
    m_busy = False

    If Len(problem) > 0 Then
        MsgBox "Stopped after " & m_totalReplaced & " replacement(s): " & problem, vbExclamation, "US to UK English"
    ElseIf m_totalReplaced > 0 Then
        MsgBox m_totalReplaced & " replacement(s) made." & vbCrLf & _
               "Use Ctrl+Z to undo (one step at a time).", vbInformation, "US to UK English"
    Else
        MsgBox "No US English words found.", vbInformation, "US to UK English"
    End If

End Sub

' The slide in the window; 0 in a view that has none
Private Function CurrentSlide() As Long
    On Error Resume Next
    CurrentSlide = ActiveWindow.View.Slide.SlideIndex
End Function

' Once a second: brings the slide being converted into the window
Private Sub ShowProgress()
    If Abs(Timer - m_shown) < 1 Then Exit Sub
    ShowSlide m_slide
    m_shown = Timer
End Sub

' DoEvents redraws the window and keeps Windows from calling PowerPoint "Not Responding"
Private Sub ShowSlide(ByVal index As Long)
    On Error Resume Next
    If index > 0 Then ActiveWindow.View.GotoSlide index
    DoEvents
End Sub

' Also inside groups and tables
Private Sub ProcessShape(shp As Shape)

    Dim child As Shape
    Dim tbl As Table
    Dim r As Long, c As Long

    If shp.Type = msoGroup Then
        For Each child In shp.GroupItems
            ProcessShape child
        Next child
    ElseIf shp.HasTable Then
        Set tbl = shp.Table
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                ConvertFrame tbl.Cell(r, c).Shape.TextFrame
            Next c
        Next r
    ElseIf shp.HasTextFrame Then
        ConvertFrame shp.TextFrame
    End If

End Sub

Private Sub ConvertFrame(tf As TextFrame)

    Dim us() As String, uk() As String
    Dim lowerText As String
    Dim names As Collection
    Dim i As Long, n As Long

    ShowProgress
    If Not tf.HasText Then Exit Sub
    lowerText = LCase$(tf.TextRange.Text)
    n = SpellingsIn(lowerText, us, uk)
    If n = 0 Then Exit Sub
    Set names = KeptNamesIn(lowerText)
    For i = 1 To n
        ReplaceWord tf, us(i), uk(i), names
    Next i

End Sub

Private Sub ReplaceWord(tf As TextFrame, usWord As String, ukWord As String, names As Collection)

    Dim tr As TextRange
    Dim after As Long

    after = 0
    Do
        Set tr = Nothing
        On Error Resume Next
        Set tr = tf.TextRange.Find(FindWhat:=usWord, After:=after, MatchCase:=msoFalse, WholeWords:=msoTrue)
        On Error GoTo 0
        If tr Is Nothing Then Exit Do
        If tr.Start <= after Then Exit Do       ' started again from the top

        If IsInName(tf, tr.Start, usWord, names) Then
            after = tr.Start + Len(usWord) - 1
        Else
            after = tr.Start + Len(ukWord) - 1
            tr.Text = SameCase(tr.Text, ukWord)
            m_totalReplaced = m_totalReplaced + 1
        End If
    Loop

End Sub

' True when the word at position start is part of one of the names
Private Function IsInName(tf As TextFrame, ByVal start As Long, usWord As String, names As Collection) As Boolean

    Dim item As Variant
    Dim p As Long

    For Each item In names
        p = InStr(item, usWord)
        Do While p > 0
            If start - (p - 1) >= 1 Then
                If LCase$(tf.TextRange.Characters(start - (p - 1), Len(item)).Text) = item Then
                    IsInName = True
                    Exit Function
                End If
            End If
            p = InStr(p + 1, item, usWord)
        Loop
    Next item

End Function
