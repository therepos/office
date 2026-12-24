Option Explicit

' =============================================================================
' MODULE: Subs
' Purpose: General formatting operations that work anywhere in the document
'          (body text, text boxes, headers, footers, etc.)
'
' Contents:
'   - DocFontSizeDecrease / DocFontSizeIncrease
'   - DocFontBlueToBlack
'   - DocSpacingSingle / SelSpacingSingle
'   - SelListAlphaRoman
'   - RunPresetFontArial / RunPresetFontEY / RunPresetFontTimes /
'     RunPresetFontCalibri
'   - SelFormatNumDecimal / SelFormatNumNoDecimal / SelFormatNumDollar /
'     SelFormatNumRepeat
'   - SelFormatDateShort / SelFormatDateLong / SelFormatDateRepeat
'   - ViewSplitVerticalToggle
' =============================================================================


' Parts of the document, for PartStories
Public Const PART_BODY As Long = 0
Public Const PART_HEADERS As Long = 1       ' and footers, and the text boxes in them
Public Const PART_NOTES As Long = 2         ' footnotes and endnotes
Public Const PART_BOXES As Long = 3


' ===== FONT SIZE =============================================================

Sub DocFontSizeDecrease()
    StepDocFontSize -1
End Sub

Sub DocFontSizeIncrease()
    StepDocFontSize 1
End Sub

Private Sub StepDocFontSize(ByVal delta As Single)
    Dim story As Variant

    Application.ScreenUpdating = False
    Application.UndoRecord.StartCustomRecord "Font size"
    For Each story In DocStories(True)
        StepFontSize story, delta, 0
    Next story
    Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True
End Sub

' Text of one size changes in one go. Mixed sizes are split: paragraphs, then words, then characters.
Public Sub StepFontSize(ByVal rng As Range, ByVal delta As Single, ByVal level As Long)
    Dim para As Paragraph
    Dim part As Range
    Dim newSize As Single

    If rng.Font.Size <> wdUndefined Then
        newSize = rng.Font.Size + delta
        If newSize >= 1 And newSize <= 1638 Then rng.Font.Size = newSize
        Exit Sub
    End If

    Select Case level
        Case 0
            For Each para In rng.Paragraphs
                StepFontSize para.Range, delta, 1
            Next para
        Case 1
            For Each part In rng.Words
                StepFontSize part, delta, 2
            Next part
        Case 2
            For Each part In rng.Characters
                StepFontSize part, delta, 3
            Next part
    End Select
End Sub



' ===== FONT COLOUR ===========================================================
' Turns every shade of blue text to black across all stories: body, tables,
' headers, footers, footnotes, endnotes, comments and text boxes. Covers plain
' RGB colours and theme colours (headings, hyperlinks). One undo step.

Public Sub DocFontBlueToBlack()

    Dim story As Variant
    Dim ur As UndoRecord
    Dim themeBlue(0 To 15) As Boolean
    Dim total As Long

    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    LoadThemeBlues ActiveDocument, themeBlue
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Blue font to black"

    For Each story In DocStories(True)
        total = total + BlueToBlackInRange(story, themeBlue)
    Next story

CleanUp:
    If Not ur Is Nothing Then
        If ur.IsRecordingCustomRecord Then ur.EndCustomRecord
    End If
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "Font"
    Else
        MsgBox total & " blue text segment(s) changed to black.", vbInformation, "Font"
    End If

End Sub

Public Function BlueToBlackInRange(ByVal rng As Range, ByRef themeBlue() As Boolean) As Long

    Dim w As Range
    Dim ch As Range
    Dim cnt As Long

    ' Fast path: whole story is one uniform colour
    If rng.Font.Color <> wdUndefined Then
        If IsBlueFont(rng.Font, themeBlue) Then
            rng.Font.Color = wdColorBlack
            BlueToBlackInRange = 1
        End If
        Exit Function
    End If

    For Each w In rng.Words
        If w.Font.Color = wdUndefined Then
            For Each ch In w.Characters
                If ch.Font.Color = wdUndefined Then
                    cnt = cnt + BlueToBlackByPosition(ch, themeBlue)
                ElseIf IsBlueFont(ch.Font, themeBlue) Then
                    ch.Font.Color = wdColorBlack
                    cnt = cnt + 1
                End If
            Next ch
        ElseIf IsBlueFont(w.Font, themeBlue) Then
            w.Font.Color = wdColorBlack
            cnt = cnt + 1
        End If
    Next w
    BlueToBlackInRange = cnt

End Function

' One "character" can still span hidden field codes: the first and last
' character of a hyperlink or other field do. Go through it position by position.
Private Function BlueToBlackByPosition(ByVal ch As Range, ByRef themeBlue() As Boolean) As Long
    Dim one As Range
    Dim pos As Long
    Dim cnt As Long

    Set one = ch.Duplicate
    For pos = ch.Start To ch.End - 1
        one.SetRange pos, pos + 1
        If IsBlueFont(one.Font, themeBlue) Then
            one.Font.Color = wdColorBlack
            cnt = cnt + 1
        End If
    Next pos
    BlueToBlackByPosition = cnt
End Function

' Marks which of the document's theme colours (by WdThemeColorIndex) are blue.
Public Sub LoadThemeBlues(ByVal doc As Document, ByRef themeBlue() As Boolean)
    Dim i As Long
    Dim slot As Long

    On Error Resume Next    ' a theme colour that cannot be read counts as not blue
    For i = 0 To 15
        Select Case i
            Case 12: slot = 2       ' Background 1 = Light 1
            Case 13: slot = 1       ' Text 1       = Dark 1
            Case 14: slot = 4       ' Background 2 = Light 2
            Case 15: slot = 3       ' Text 2       = Dark 2
            Case Else: slot = i + 1 ' Dark/Light 1-2, Accent 1-6, Hyperlink, Followed
        End Select
        themeBlue(i) = IsBlueRGB(doc.DocumentTheme.ThemeColorScheme.Colors(slot).RGB)
    Next i
    Err.Clear               ' or the caller takes it for its own error
End Sub

Private Function IsBlueFont(ByVal f As Font, ByRef themeBlue() As Boolean) As Boolean
    Dim c As Long

    c = f.Color
    If c = wdColorAutomatic Or c = wdUndefined Then Exit Function
    If c >= 0 And c <= &HFFFFFF Then
        IsBlueFont = IsBlueRGB(c)
    ElseIf (c And &HF0000000) = &HD0000000 Then
        ' Theme colour: the top byte is &HD0 + the theme colour index.
        ' Tints and shades keep the hue, so the base colour decides.
        IsBlueFont = themeBlue((c And &HF000000) \ &H1000000)
    End If
End Function

Private Function IsBlueRGB(ByVal c As Long) As Boolean
    ' Hue/saturation/lightness bounds treated as "blue"
    Const BLUE_HUE_MIN As Double = 185     ' just past cyan/teal
    Const BLUE_HUE_MAX As Double = 260     ' just before purple
    Const BLUE_SAT_MIN As Double = 0.12    ' excludes greys
    Const BLUE_LIGHT_MAX As Double = 0.97  ' excludes near-white

    Dim r As Double, g As Double, b As Double
    Dim mx As Double, mn As Double, d As Double
    Dim h As Double, s As Double, l As Double

    If c < 0 Or c > &HFFFFFF Then Exit Function

    r = (c And &HFF) / 255#
    g = ((c \ &H100) And &HFF) / 255#
    b = ((c \ &H10000) And &HFF) / 255#

    mx = r: If g > mx Then mx = g
    If b > mx Then mx = b
    mn = r: If g < mn Then mn = g
    If b < mn Then mn = b
    d = mx - mn
    If d = 0 Then Exit Function          ' pure grey/black/white

    l = (mx + mn) / 2
    s = d / (1 - Abs(2 * l - 1))

    If mx = r Then
        h = 60 * ((g - b) / d)
    ElseIf mx = g Then
        h = 60 * ((b - r) / d + 2)
    Else
        h = 60 * ((r - g) / d + 4)
    End If
    If h < 0 Then h = h + 360

    IsBlueRGB = (h >= BLUE_HUE_MIN And h <= BLUE_HUE_MAX _
                 And s >= BLUE_SAT_MIN And l <= BLUE_LIGHT_MAX)
End Function


' ===== SPACING ===============================================================

Sub DocSpacingSingle()

    Dim story As Variant

    Application.ScreenUpdating = False
    Application.UndoRecord.StartCustomRecord "Single spacing"
    For Each story In DocStories(False)
        SetSingleSpacing story.ParagraphFormat
    Next story
    Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True

End Sub

' The selected paragraphs, or the one the cursor is in
Sub SelSpacingSingle()
    Application.UndoRecord.StartCustomRecord "Single spacing"
    SetSingleSpacing Selection.ParagraphFormat
    Application.UndoRecord.EndCustomRecord
End Sub

' Single line spacing and no gaps between the paragraphs
Private Sub SetSingleSpacing(ByVal pf As ParagraphFormat)
    With pf
        .SpaceBeforeAuto = False
        .SpaceBefore = 0
        .SpaceAfterAuto = False
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
    End With
End Sub



' ===== LIST — ALPHA / ROMAN ==================================================

Sub SelListAlphaRoman()

    Dim lt As ListTemplate
    Dim rng As Range
    Dim startLevel As Long
    Dim prevPara As Paragraph

    Set rng = Selection.Range
    startLevel = 0
    ' The first paragraph decides: a selection of mixed levels has no level of its own
    If rng.Paragraphs(1).Range.ListFormat.ListType <> wdListNoNumbering Then
        startLevel = rng.Paragraphs(1).Range.ListFormat.ListLevelNumber
        rng.ListFormat.RemoveNumbers
    Else
        If rng.Paragraphs(1).Range.Start > 0 Then
            Set prevPara = rng.Paragraphs(1).Previous
            If Not prevPara Is Nothing Then
                If prevPara.Range.ListFormat.ListType <> wdListNoNumbering Then
                    startLevel = prevPara.Range.ListFormat.ListLevelNumber + 1
                End If
            End If
        End If
    End If

    If startLevel < 1 Then startLevel = 1
    If startLevel > 8 Then startLevel = 8

    Set lt = ActiveDocument.ListTemplates.Add(OutlineNumbered:=True)

    With lt.ListLevels(startLevel)
        .NumberStyle = wdListNumberStyleLowercaseLetter
        .NumberFormat = "(%" & startLevel & ")"
        .TrailingCharacter = wdTrailingTab
        .NumberPosition = CentimetersToPoints(0.63 * (startLevel - 1))
        .TextPosition = CentimetersToPoints(0.63 * startLevel)
        .TabPosition = wdUndefined
        .ResetOnHigher = startLevel - 1
        .StartAt = 1
    End With

    If startLevel + 1 <= 9 Then
        With lt.ListLevels(startLevel + 1)
            .NumberStyle = wdListNumberStyleLowercaseRoman
            .NumberFormat = "(%" & (startLevel + 1) & ")"
            .TrailingCharacter = wdTrailingTab
            .NumberPosition = CentimetersToPoints(0.63 * startLevel)
            .TextPosition = CentimetersToPoints(0.63 * (startLevel + 1))
            .TabPosition = wdUndefined
            .ResetOnHigher = startLevel
            .StartAt = 1
        End With
    End If

    rng.ListFormat.ApplyListTemplateWithLevel _
        ListTemplate:=lt, _
        ContinuePreviousList:=False, _
        ApplyTo:=wdListApplyToSelection, _
        DefaultListBehavior:=wdWord10ListBehavior, _
        ApplyLevel:=startLevel

End Sub


' ===== FONT PRESET ===========================================================

Public Sub RunPresetFontArial()
    ApplyFontToDocument "Arial"
End Sub

Public Sub RunPresetFontEY()
    ApplyFontToDocument "EYInterstate Light"
End Sub

Public Sub RunPresetFontTimes()
    ApplyFontToDocument "Times New Roman"
End Sub

Public Sub RunPresetFontCalibri()
    ApplyFontToDocument "Calibri"
End Sub

Private Sub ApplyFontToDocument(f As String)

    Dim story As Variant

    Application.ScreenUpdating = False

    For Each story In DocStories(True)
        story.Font.Name = f
    Next story

    Application.ScreenUpdating = True
    MsgBox "Font applied: " & f, vbInformation, "Font"

End Sub


' ===== NUMBER FORMATTING — WORKS ON ANY SELECTED TEXT ========================

Public Sub SelFormatNumNoDecimal()
    SavePref "LastNumFmt", "#,##0"
    SavePref "LastNumPrefix", ""
    FormatSelectedNumbers "#,##0", ""
End Sub

Public Sub SelFormatNumDecimal()
    SavePref "LastNumFmt", "#,##0.00"
    SavePref "LastNumPrefix", ""
    FormatSelectedNumbers "#,##0.00", ""
End Sub

Public Sub SelFormatNumDollar()
    SavePref "LastNumFmt", "#,##0.00"
    SavePref "LastNumPrefix", "$"
    FormatSelectedNumbers "#,##0.00", "$"
End Sub

Public Sub SelFormatNumRepeat()
    FormatSelectedNumbers _
        GetPref("LastNumFmt", "#,##0.00"), _
        GetPref("LastNumPrefix", "")
End Sub

Private Sub FormatSelectedNumbers(fmt As String, prefix As String)

    Dim cel As Cell
    Dim rng As Range
    Dim fieldFormat As String

    ' Build Word field format string with bracket negatives
    If Len(prefix) > 0 Then
        fieldFormat = " \# ""'" & prefix & " '" & fmt & ";'" & prefix & " '(" & fmt & ")"""
    Else
        fieldFormat = " \# """ & fmt & ";(" & fmt & ")"""
    End If

    ' --- Case 1: Inside a table with cells selected ---
    If Selection.Information(wdWithInTable) Then
        If Selection.Cells.Count > 0 Then
            For Each cel In Selection.Cells
                Set rng = cel.Range
                rng.End = rng.End - 1
                FormatNumbersIn rng, fmt, prefix, fieldFormat
            Next cel
            Exit Sub
        End If
    End If

    ' --- Case 2: Any other text selection (body, text box, header, etc.) ---
    FormatNumbersIn Selection.Range, fmt, prefix, fieldFormat

End Sub

Private Sub FormatNumbersIn(rng As Range, fmt As String, prefix As String, fieldFormat As String)

    Dim i As Long
    Dim part As Range

    If rng.Fields.Count > 0 Then
        FormatNumberFields rng, fieldFormat
        Exit Sub
    End If

    ' One paragraph at a time, last one first: two numbers on two lines stay two numbers
    For i = rng.Paragraphs.Count To 1 Step -1
        Set part = LineText(rng, i)
        If Not part Is Nothing Then FormatNumInRange part, fmt, prefix
    Next i

End Sub

' Formulas, and other fields that show a number. A hyperlink or a field that shows text is left alone.
Private Sub FormatNumberFields(rng As Range, fieldFormat As String)

    Dim fld As Field
    Dim code As String
    Dim changed As Boolean

    For Each fld In rng.Fields
        If ShowsNumber(fld) Then
            code = fld.code.Text
            If InStr(code, "\#") > 0 Then
                code = Left(code, InStr(code, "\#") - 1)
            End If
            If InStr(code, "\*") > 0 Then
                code = Left(code, InStr(code, "\*") - 1)
            End If
            fld.code.Text = " " & Trim(code) & fieldFormat
            fld.Update
            changed = True
        End If
    Next fld
    If changed Then rng.ParagraphFormat.Alignment = wdAlignParagraphRight

End Sub

Private Function ShowsNumber(fld As Field) As Boolean
    Dim shown As String

    If fld.Type = wdFieldExpression Then
        ShowsNumber = True
    ElseIf fld.Type <> wdFieldHyperlink Then
        On Error Resume Next        ' some fields have no result
        shown = fld.Result.Text
        On Error GoTo 0
        ShowsNumber = IsPlainNumber(CleanNumericText(shown))
    End If
End Function

Private Sub FormatNumInRange(rng As Range, fmt As String, prefix As String)

    Dim cellText As String

    cellText = CleanNumericText(rng.Text)

    If IsPlainNumber(cellText) Then
        rng.Text = FormatValue(CDbl(cellText), fmt, prefix)
        rng.Font.Color = wdColorAutomatic
        rng.ParagraphFormat.Alignment = wdAlignParagraphRight
    End If

End Sub



' ===== DATE FORMATTING — WORKS ON ANY SELECTED TEXT ==========================

Public Sub SelFormatDateShort()
    SavePref "LastDateFmt", "DD-MMM-YY"
    FormatSelectedDates "DD-MMM-YY"
End Sub

Public Sub SelFormatDateLong()
    SavePref "LastDateFmt", "DD MMMM YYYY"
    FormatSelectedDates "DD MMMM YYYY"
End Sub

Public Sub SelFormatDateRepeat()
    ' Earlier versions saved the long format with dashes
    FormatSelectedDates Replace(GetPref("LastDateFmt", "DD-MMM-YY"), "DD-MMMM-YYYY", "DD MMMM YYYY")
End Sub

Private Sub FormatSelectedDates(fmt As String)

    Dim cel As Cell
    Dim rng As Range

    ' --- Case 1: Inside a table with cells selected ---
    If Selection.Information(wdWithInTable) Then
        If Selection.Cells.Count > 0 Then
            For Each cel In Selection.Cells
                Set rng = cel.Range
                rng.End = rng.End - 1
                FormatDatesIn rng, fmt
            Next cel
            Exit Sub
        End If
    End If

    ' --- Case 2: Any other text selection ---
    FormatDatesIn Selection.Range, fmt

End Sub

Private Sub FormatDatesIn(rng As Range, fmt As String)

    Dim i As Long
    Dim part As Range

    For i = rng.Paragraphs.Count To 1 Step -1
        Set part = LineText(rng, i)
        If Not part Is Nothing Then
            If IsCalendarDate(part.Text) Then part.Text = Format(CDate(Trim$(part.Text)), fmt)
        End If
    Next i

End Sub



' ===== VIEW ==================================================================

Sub ViewSplitVerticalToggle()

    Dim doc As Document
    Set doc = ActiveDocument

    If doc.Windows.Count > 1 Then
        Do While doc.Windows.Count > 1
            doc.Windows(doc.Windows.Count).Close
        Loop
        doc.Windows(1).Activate
        doc.Windows(1).WindowState = wdWindowStateMaximize
        Exit Sub
    End If

    Dim win1 As Window
    Dim win2 As Window
    Dim halfW As Long
    Dim fullH As Long
    Dim overlap As Long

    Set win1 = ActiveWindow
    win1.WindowState = wdWindowStateMaximize

    halfW = Application.UsableWidth / 2
    fullH = Application.UsableHeight
    overlap = 8

    ' The windows themselves, not their numbers: Word renumbers them when one is added
    Set win2 = win1.NewWindow

    With win1
        .WindowState = wdWindowStateNormal
        .Left = 0
        .Top = 0
        .Width = halfW + overlap
        .Height = fullH
    End With

    With win2
        .WindowState = wdWindowStateNormal
        .Left = halfW - overlap
        .Top = 0
        .Width = halfW + overlap
        .Height = fullH
    End With

    win1.Activate

End Sub



' ===== HELPERS ===============================================================

Private Function FormatValue(val As Double, fmt As String, prefix As String) As String
    Dim result As String
    If val < 0 Then
        result = "(" & Format(Abs(val), fmt) & ")"
    Else
        result = Format(val, fmt)
    End If
    If Len(prefix) > 0 Then
        result = prefix & " " & result
    End If
    FormatValue = result
End Function

' The number in a piece of text, without separators: "$ (1,230.00)" gives "-1230.00".
' A line break inside the text stays, so two numbers are never joined into one.
Public Function CleanNumericText(ByVal s As String) As String
    Dim t As String
    t = Replace(s, Chr(160), " ")
    t = Replace(t, vbTab, " ")
    t = Trim$(t)
    Do While Len(t) > 0
        If InStr(vbCr & vbLf & Chr(7) & " ", Right$(t, 1)) = 0 Then Exit Do     ' Chr(7): end of a table cell
        t = Left$(t, Len(t) - 1)
    Loop
    t = Replace(t, ",", "")
    t = Replace(t, "$", "")
    t = Trim$(t)
    If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then t = "-" & Trim$(Mid$(t, 2, Len(t) - 2))
    CleanNumericText = t
End Function

' True for digits with an optional sign and decimal point. IsNumeric alone also takes codes such as 1D3 or &H10.
Public Function IsPlainNumber(ByVal s As String) As Boolean
    If s Like "*[!0-9.+-]*" Then Exit Function
    If Not (s Like "*[0-9]*") Then Exit Function
    IsPlainNumber = IsNumeric(s)
End Function

' True for a date. IsDate alone also takes amounts (13.50) and times (10:30).
Private Function IsCalendarDate(ByVal s As String) As Boolean
    s = Trim$(s)
    If IsPlainNumber(CleanNumericText(s)) Then Exit Function
    If Not IsDate(s) Then Exit Function
    IsCalendarDate = (Int(CDbl(CDate(s))) <> 0)
End Function

' Paragraph i of rng, only the part inside rng and without its paragraph mark; Nothing when it is empty
Private Function LineText(rng As Range, ByVal i As Long) As Range
    Dim part As Range

    Set part = rng.Paragraphs(i).Range
    If part.Start < rng.Start Then part.Start = rng.Start
    If part.End > rng.End Then part.End = rng.End
    Do While part.End > part.Start
        If InStr(vbCr & Chr(7), Right$(part.Text, 1)) = 0 Then Exit Do
        part.End = part.End - 1
    Loop
    If part.End > part.Start Then Set LineText = part
End Function

' Every text of the document: body, footnotes, endnotes, text boxes, the headers and footers of every
' section and the text boxes in them, and the comments when withComments is True
Public Function DocStories(ByVal withComments As Boolean) As Collection
    Dim found As New Collection
    Dim story As Variant
    Dim part As Long

    For part = PART_BODY To PART_BOXES
        For Each story In PartStories(part)
            found.Add story
        Next story
    Next part
    If withComments Then AddStories found, wdCommentsStory, wdCommentsStory
    Set DocStories = found
End Function

' The texts of one part of the document (PART_BODY to PART_BOXES)
Public Function PartStories(ByVal part As Long) As Collection
    Dim found As New Collection
    Dim sec As Section
    Dim hf As HeaderFooter

    Select Case part
        Case PART_BODY
            AddStories found, wdMainTextStory, wdMainTextStory
        Case PART_NOTES
            AddStories found, wdFootnotesStory, wdEndnotesStory
        Case PART_BOXES
            AddStories found, wdTextFrameStory, wdTextFrameStory
        Case PART_HEADERS
            For Each sec In ActiveDocument.Sections
                For Each hf In sec.Headers
                    AddHeaderFooter found, hf, sec.Index
                Next hf
                For Each hf In sec.Footers
                    AddHeaderFooter found, hf, sec.Index
                Next hf
            Next sec
    End Select
    Set PartStories = found
End Function

Private Sub AddStories(found As Collection, ByVal kind1 As Long, ByVal kind2 As Long)
    Dim story As Range
    Dim rng As Range

    For Each story In ActiveDocument.StoryRanges
        If story.StoryType = kind1 Or story.StoryType = kind2 Then
            Set rng = story
            Do While Not rng Is Nothing
                found.Add rng
                Set rng = rng.NextStoryRange
            Loop
        End If
    Next story
End Sub

' One that is linked to the section before is the same text, already in the list
Private Sub AddHeaderFooter(found As Collection, hf As HeaderFooter, ByVal secIndex As Long)
    Dim shp As Shape

    If Not hf.Exists Then Exit Sub
    If secIndex > 1 Then
        If hf.LinkToPrevious Then Exit Sub
    End If
    found.Add hf.Range
    For Each shp In hf.Range.ShapeRange
        AddShapeText found, shp
    Next shp
End Sub

Private Sub AddShapeText(found As Collection, shp As Shape)
    On Error Resume Next        ' a picture or line has no text
    Dim hasText As Boolean
    hasText = shp.TextFrame.HasText
    If hasText Then found.Add shp.TextFrame.TextRange
    Err.Clear
End Sub



' ===== FORMS =================================================================

' Puts a control on a form: kind is "Label", "ComboBox", ... Positions and sizes are in points.
Public Function AddFormControl(frm As Object, kind As String, ByVal x As Single, ByVal y As Single, _
                               ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = frm.Controls.Add("Forms." & kind & ".1")
    c.Left = x
    c.Top = y
    c.Width = w
    c.Height = h
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    Set AddFormControl = c
End Function


' ===== PREFERENCE STORAGE ====================================================
' Uses Windows registry (HKEY_CURRENT_USER — no admin rights needed)
' so preferences persist across all documents for the user.

Public Sub SavePref(key As String, val As String)
    SaveSetting "WordUI", "Preferences", key, val
End Sub

Public Function GetPref(key As String, defaultVal As String) As String
    GetPref = GetSetting("WordUI", "Preferences", key, defaultVal)
End Function
