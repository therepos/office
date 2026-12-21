Option Explicit

' =============================================================================
' MODULE: Subs
' Purpose: General formatting operations that work anywhere in the document
'          (body text, text boxes, headers, footers, etc.)
'
' Contents:
'   - DocFontSizeDecrease / DocFontSizeIncrease
'   - DocFontBlueToBlack
'   - DocSpacingSingle
'   - SelListAlphaRoman
'   - RunPresetFontArial / RunPresetFontEY / RunPresetFontTimes /
'     RunPresetFontCalibri / RunPresetFontRepeat
'   - SelFormatNumDecimal / SelFormatNumNoDecimal / SelFormatNumDollar /
'     SelFormatNumRepeat
'   - SelFormatDateShort / SelFormatDateLong / SelFormatDateRepeat
'   - ViewSplitVerticalToggle
' =============================================================================


' ===== FONT SIZE =============================================================

Sub DocFontSizeDecrease()

    Dim para As Paragraph
    Dim rng As Range

    Application.ScreenUpdating = False
    For Each para In ActiveDocument.Paragraphs
        Set rng = para.Range
        If rng.Font.Size > 1 Then
            rng.Font.Size = rng.Font.Size - 1
        End If
    Next para
    Application.ScreenUpdating = True

End Sub

Sub DocFontSizeIncrease()

    Dim para As Paragraph
    Dim rng As Range

    Application.ScreenUpdating = False
    For Each para In ActiveDocument.Paragraphs
        Set rng = para.Range
        rng.Font.Size = rng.Font.Size + 1
    Next para
    Application.ScreenUpdating = True

End Sub


' ===== FONT COLOUR ===========================================================
' Turns every shade of blue text to black across all stories: body, tables,
' headers, footers, footnotes, endnotes, comments and text boxes. Covers plain
' RGB colours and theme colours (headings, hyperlinks). One undo step.

Public Sub DocFontBlueToBlack()

    Dim story As Range
    Dim rng As Range
    Dim ur As UndoRecord
    Dim themeBlue(0 To 15) As Boolean
    Dim total As Long

    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    LoadThemeBlues ActiveDocument, themeBlue
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Blue font to black"

    For Each story In ActiveDocument.StoryRanges
        Set rng = story
        Do While Not rng Is Nothing
            total = total + BlueToBlackInRange(rng, themeBlue)
            Set rng = rng.NextStoryRange
        Loop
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

Private Function BlueToBlackInRange(ByVal rng As Range, ByRef themeBlue() As Boolean) As Long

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
Private Sub LoadThemeBlues(ByVal doc As Document, ByRef themeBlue() As Boolean)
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

    Dim sr As Range
    Dim storyType As Variant
    Dim storyTypes As Variant

    Application.ScreenUpdating = False
    storyTypes = Array(wdMainTextStory, wdFootnotesStory, wdEndnotesStory, _
                       wdPrimaryHeaderStory, wdPrimaryFooterStory, _
                       wdFirstPageHeaderStory, wdFirstPageFooterStory, _
                       wdEvenPagesHeaderStory, wdEvenPagesFooterStory, _
                       wdTextFrameStory)

    For Each storyType In storyTypes
        Set sr = Nothing
        On Error Resume Next
        Set sr = ActiveDocument.StoryRanges(storyType)
        On Error GoTo 0

        If Not sr Is Nothing Then
            With sr.ParagraphFormat
                .SpaceBefore = 0
                .SpaceBeforeAuto = False
                .SpaceAfter = 0
                .SpaceAfterAuto = False
                .LineSpacingRule = wdLineSpaceSingle
            End With
        End If
    Next storyType
    Application.ScreenUpdating = True

End Sub


' ===== LIST — ALPHA / ROMAN ==================================================

Sub SelListAlphaRoman()

    Dim lt As ListTemplate
    Dim rng As Range
    Dim startLevel As Long
    Dim prevPara As Paragraph

    Set rng = Selection.Range
    startLevel = 0
    If rng.ListFormat.ListType <> wdListNoNumbering Then
        startLevel = rng.ListFormat.ListLevelNumber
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
        DefaultListBehavior:=wdWord10ListBehavior

End Sub


' ===== FONT PRESET ===========================================================

Public Sub RunPresetFontArial()
    SavePref "LastFont", "Arial"
    ApplyFontToDocument "Arial"
End Sub

Public Sub RunPresetFontEY()
    SavePref "LastFont", "EYInterstate Light"
    ApplyFontToDocument "EYInterstate Light"
End Sub

Public Sub RunPresetFontTimes()
    SavePref "LastFont", "Times New Roman"
    ApplyFontToDocument "Times New Roman"
End Sub

Public Sub RunPresetFontCalibri()
    SavePref "LastFont", "Calibri"
    ApplyFontToDocument "Calibri"
End Sub

Public Sub RunPresetFontRepeat()
    ApplyFontToDocument GetPref("LastFont", "Arial")
End Sub

Private Sub ApplyFontToDocument(f As String)

    Dim sr As Range

    Application.ScreenUpdating = False

    For Each sr In ActiveDocument.StoryRanges
        Do
            sr.Font.Name = f
            Set sr = sr.NextStoryRange
        Loop Until sr Is Nothing
    Next sr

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

    Dim rng As Range
    Dim fld As Field
    Dim code As String
    Dim fieldFormat As String

    Set rng = Selection.Range

    ' Build Word field format string with bracket negatives
    If Len(prefix) > 0 Then
        fieldFormat = " \# ""'" & prefix & " '" & fmt & ";'" & prefix & " '(" & fmt & ")"""
    Else
        fieldFormat = " \# """ & fmt & ";(" & fmt & ")"""
    End If

    ' --- Case 1: Inside a table with cells selected ---
    If Selection.Information(wdWithInTable) Then
        If Selection.Cells.Count > 0 Then
            Dim cel As Cell
            For Each cel In Selection.Cells
                Set rng = cel.Range
                rng.End = rng.End - 1

                If rng.Fields.Count > 0 Then
                    For Each fld In rng.Fields
                        code = fld.code.Text
                        If InStr(code, "\#") > 0 Then
                            code = Left(code, InStr(code, "\#") - 1)
                        End If
                        If InStr(code, "\*") > 0 Then
                            code = Left(code, InStr(code, "\*") - 1)
                        End If
                        fld.code.Text = Trim(code) & fieldFormat
                        fld.Update
                    Next fld
                    Set rng = cel.Range
                    rng.End = rng.End - 1
                    rng.ParagraphFormat.Alignment = wdAlignParagraphRight
                Else
                    FormatNumInRange rng, fmt, prefix
                End If
            Next cel
            Exit Sub
        End If
    End If

    ' --- Case 2: Any other text selection (body, text box, header, etc.) ---
    If rng.Fields.Count > 0 Then
        For Each fld In rng.Fields
            code = fld.code.Text
            If InStr(code, "\#") > 0 Then
                code = Left(code, InStr(code, "\#") - 1)
            End If
            If InStr(code, "\*") > 0 Then
                code = Left(code, InStr(code, "\*") - 1)
            End If
            fld.code.Text = Trim(code) & fieldFormat
            fld.Update
        Next fld
        rng.ParagraphFormat.Alignment = wdAlignParagraphRight
    Else
        FormatNumInRange rng, fmt, prefix
    End If

End Sub

Private Sub FormatNumInRange(rng As Range, fmt As String, prefix As String)

    Dim cellText As String
    Dim val As Double

    cellText = CleanNumericText(rng.Text)

    If IsNumeric(cellText) And Len(cellText) > 0 Then
        val = CDbl(cellText)
        rng.Text = FormatValue(val, fmt, prefix)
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
    SavePref "LastDateFmt", "DD-MMMM-YYYY"
    FormatSelectedDates "DD-MMMM-YYYY"
End Sub

Public Sub SelFormatDateRepeat()
    FormatSelectedDates GetPref("LastDateFmt", "DD-MMM-YY")
End Sub

Private Sub FormatSelectedDates(fmt As String)

    Dim rng As Range
    Set rng = Selection.Range

    ' --- Case 1: Inside a table with cells selected ---
    If Selection.Information(wdWithInTable) Then
        If Selection.Cells.Count > 0 Then
            Dim cel As Cell
            For Each cel In Selection.Cells
                Set rng = cel.Range
                rng.End = rng.End - 1
                FormatDateInRange rng, fmt
            Next cel
            Exit Sub
        End If
    End If

    ' --- Case 2: Any other text selection ---
    FormatDateInRange rng, fmt

End Sub

Private Sub FormatDateInRange(rng As Range, fmt As String)

    Dim cellText As String
    cellText = Trim$(rng.Text)

    If IsDate(cellText) Then
        rng.Text = Format(CDate(cellText), fmt)
    End If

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

    Dim Win1 As Long
    Dim Win2 As Long
    Dim halfW As Long
    Dim fullH As Long
    Dim overlap As Long

    ActiveWindow.WindowState = wdWindowStateMaximize

    halfW = Application.UsableWidth / 2
    fullH = Application.UsableHeight
    overlap = 8

    Win1 = ActiveWindow.Index

    ActiveWindow.NewWindow
    Win2 = ActiveWindow.Index

    With Windows(Win1)
        .WindowState = wdWindowStateNormal
        .Left = 0
        .Top = 0
        .Width = halfW + overlap
        .Height = fullH
    End With

    With Windows(Win2)
        .WindowState = wdWindowStateNormal
        .Left = halfW - overlap
        .Top = 0
        .Width = halfW + overlap
        .Height = fullH
    End With

    Windows(Win1).Activate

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

Private Function CleanNumericText(s As String) As String
    Dim t As String
    t = Trim$(s)
    t = Replace(t, ",", "")
    t = Replace(t, "$", "")
    t = Replace(t, vbTab, "")
    t = Replace(t, vbCr, "")
    t = Replace(t, vbLf, "")
    t = Replace(t, Chr(7), "")  ' Word table cell end marker
    If InStr(t, "(") > 0 And InStr(t, ")") > 0 Then
        t = Replace(t, "(", "-")
        t = Replace(t, ")", "")
    End If
    CleanNumericText = Trim$(t)
End Function


' ===== PREFERENCE STORAGE ====================================================
' Uses Windows registry (HKEY_CURRENT_USER — no admin rights needed)
' so preferences persist across all documents for the user.

Private Sub SavePref(key As String, val As String)
    SaveSetting "WordUI", "Preferences", key, val
End Sub

Private Function GetPref(key As String, defaultVal As String) As String
    GetPref = GetSetting("WordUI", "Preferences", key, defaultVal)
End Function
