Option Explicit

' ============================================================
' US to UK English Converter
' ============================================================
' The words are in module Spelling. Each text of the document
' is read once, and Word searches only for the words that are
' in it, so the length of the list hardly matters. The status
' bar shows how far it is.
' ============================================================

Private Const LARGE_TEXT As Long = 300000       ' characters; about 100 pages
Private m_busy As Boolean
Private m_shown As Single                       ' when the progress was last shown
Private m_share As Double                       ' how much is done, 0 to 1

Public Function ConvertIsRunning() As Boolean
    ConvertIsRunning = m_busy
End Function

Public Sub ConvertUStoUK()

    Dim us() As String, uk() As String
    Dim stories As Collection
    Dim story As Variant
    Dim lowerText As String
    Dim size As Double, done As Double
    Dim names As Collection
    Dim i As Long, n As Long
    Dim total As Long
    Dim problem As String
    Dim hadStatusBar As Boolean

    If m_busy Then Exit Sub                     ' pressed again while it runs
    m_busy = True
    On Error GoTo CleanUp
    hadStatusBar = Application.DisplayStatusBar
    If Not hadStatusBar Then Application.DisplayStatusBar = True
    Application.StatusBar = "US to UK English: reading the document... please wait"
    DoEvents

    ' Every text but the comments
    Set stories = DocStories(False)
    For Each story In stories
        size = size + story.End - story.Start
    Next story
    If size > LARGE_TEXT Then
        If MsgBox("This is a long document, so this can take a while." & vbCrLf & _
                  "The bar at the bottom of Word shows the progress. Please leave Word open until it is done.", _
                  vbOKCancel + vbInformation, "US to UK English") = vbCancel Then
            m_busy = False
            Application.StatusBar = ""
            If Not hadStatusBar Then Application.DisplayStatusBar = False
            Exit Sub
        End If
    End If

    Application.ScreenUpdating = False
    Application.UndoRecord.StartCustomRecord "US to UK Conversion"
    System.Cursor = wdCursorWait
    m_shown = -1
    m_share = 0
    ShowProgress

    For Each story In stories
        lowerText = LCase$(story.Text)
        If Len(lowerText) > 1 Then
            n = SpellingsIn(lowerText, us, uk)
            If n > 0 Then Set names = KeptNamesIn(lowerText)
            For i = 1 To n
                If ReplaceWord(story, us(i), uk(i), names) Then total = total + 1
                m_share = (done + Len(lowerText) * (i / n)) / size
                ShowProgress
            Next i
        End If
        done = done + Len(lowerText)
        m_share = done / size
        ShowProgress
    Next story

CleanUp:
    If Err.Number <> 0 Then problem = Err.Description
    m_busy = False
    If Application.UndoRecord.IsRecordingCustomRecord Then Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True
    Application.StatusBar = ""
    System.Cursor = wdCursorNormal
    If Not hadStatusBar Then Application.DisplayStatusBar = False

    If Len(problem) > 0 Then
        MsgBox "Stopped: " & problem, vbExclamation, "US to UK English"
    ElseIf total > 0 Then
        MsgBox total & " US word(s) changed to UK spelling. Ctrl+Z to undo.", vbInformation, "US to UK English"
    Else
        MsgBox "No US English words found.", vbInformation, "US to UK English"
    End If

End Sub

' The share done, on the status bar, at most twice a second. DoEvents keeps Windows from
' calling Word "Not Responding".
Private Sub ShowProgress()
    If m_shown >= 0 And Abs(Timer - m_shown) < 0.5 Then Exit Sub
    m_shown = Timer
    If m_share > 1 Then m_share = 1
    Application.StatusBar = "Converting US to UK English... " & Format$(m_share, "0%") & " - please wait"
    DoEvents
End Sub

' Replaces a whole word all through rng; True when it was there
Private Function ReplaceWord(ByVal rng As Range, usWord As String, ukWord As String, names As Collection) As Boolean

    Dim hit As Range
    Dim hits As New Collection
    Dim item As Variant
    Dim inName As Boolean
    Dim lastEnd As Long

    Set hit = rng.Duplicate
    With hit.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = usWord
        .Replacement.Text = ukWord
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = True
        .MatchWildcards = False
        .MatchSoundsLike = False        ' Word keeps these two from the last search
        .MatchAllWordForms = False
    End With

    For Each item In names
        If InStr(item, usWord) > 0 Then inName = True
    Next item

    ' The quick way, unless the word is also in a name that keeps it
    If Not inName Then
        ReplaceWord = hit.Find.Execute(Replace:=wdReplaceAll)
        Exit Function
    End If

    lastEnd = -1
    Do While hit.Find.Execute
        If hit.End <= lastEnd Then Exit Do
        lastEnd = hit.End
        If Not IsInName(hit, usWord, names) Then hits.Add hit.Duplicate
        hit.Collapse wdCollapseEnd
        ShowProgress
    Loop
    For Each item In hits
        item.Text = SameCase(item.Text, ukWord)
        ReplaceWord = True
        ShowProgress
    Next item

End Function

' True when the word found at hit is part of one of the names
Private Function IsInName(hit As Range, usWord As String, names As Collection) As Boolean

    Dim item As Variant
    Dim around As Range
    Dim p As Long

    For Each item In names
        p = InStr(item, usWord)
        Do While p > 0
            Set around = hit.Duplicate
            around.MoveStart wdCharacter, -(p - 1)
            around.MoveEnd wdCharacter, Len(item) - (p - 1) - Len(usWord)
            If LCase$(around.Text) = item Then
                IsInName = True
                Exit Function
            End If
            p = InStr(p + 1, item, usWord)
        Loop
    Next item

End Function
