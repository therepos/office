Attribute VB_Name = "Subs"
Option Explicit

' =============================================================================
' MODULE: Subs
' Purpose: General formatting operations for PowerPoint presentations.
'          Works across ALL text in every slide — regular shapes, tables,
'          grouped shapes, and placeholders.
'
' Uses TextFrame / TextRange (not TextFrame2) for reliability.
' A shared recursive helper (ProcessShapeForEachRun / ProcessShapeFont)
' ensures tables and groups are never skipped.
' =============================================================================


' ===== FONT SIZE =============================================================

Sub DeckFontSizeDecrease()
    Dim sld As Slide
    For Each sld In ActivePresentation.slides
        Dim shp As Shape
        For Each shp In sld.Shapes
            AdjustShapeFontSize shp, -1
        Next shp
    Next sld
End Sub

Sub DeckFontSizeIncrease()
    Dim sld As Slide
    For Each sld In ActivePresentation.slides
        Dim shp As Shape
        For Each shp In sld.Shapes
            AdjustShapeFontSize shp, 1
        Next shp
    Next sld
End Sub

' --- Recursive font-size adjuster ---
Private Sub AdjustShapeFontSize(shp As Shape, delta As Long)
    Dim tr As TextRange
    Dim run As TextRange
    Dim i As Long

    On Error Resume Next

    ' --- Group: recurse into each child ---
    If shp.Type = msoGroup Then
        Dim child As Shape
        For Each child In shp.GroupItems
            AdjustShapeFontSize child, delta
        Next child
        Exit Sub
    End If

    ' --- Table: iterate every cell ---
    If shp.HasTable Then
        Dim tbl As Table
        Dim r As Long, c As Long
        Set tbl = shp.Table
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                If Not IsRepeatCell(tbl, r, c) Then
                    Set tr = tbl.Cell(r, c).Shape.TextFrame.TextRange
                    For i = 1 To tr.Runs.Count
                        Set run = tr.Runs(i)
                        If run.Font.Size + delta >= 1 Then
                            run.Font.Size = run.Font.Size + delta
                        End If
                    Next i
                End If
            Next c
        Next r
        Exit Sub
    End If

    ' --- Regular text frame ---
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Set tr = shp.TextFrame.TextRange
            For i = 1 To tr.Runs.Count
                Set run = tr.Runs(i)
                If run.Font.Size + delta >= 1 Then
                    run.Font.Size = run.Font.Size + delta
                End If
            Next i
        End If
    End If

    On Error GoTo 0
End Sub


' ===== SPACING ===============================================================

Sub DeckSpacingSingle()
    Dim sld As Slide
    For Each sld In ActivePresentation.slides
        Dim shp As Shape
        For Each shp In sld.Shapes
            ApplyShapeSingleSpacing shp
        Next shp
    Next sld
End Sub

Private Sub ApplyShapeSingleSpacing(shp As Shape)
    Dim tr As TextRange

    On Error Resume Next

    ' --- Group ---
    If shp.Type = msoGroup Then
        Dim child As Shape
        For Each child In shp.GroupItems
            ApplyShapeSingleSpacing child
        Next child
        Exit Sub
    End If

    ' --- Table ---
    If shp.HasTable Then
        Dim tbl As Table
        Dim r As Long, c As Long
        Set tbl = shp.Table
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                Err.Clear
                Set tr = tbl.Cell(r, c).Shape.TextFrame.TextRange
                With tr.ParagraphFormat
                    .LineRuleBefore = msoFalse
                    .SpaceBefore = 0
                    .LineRuleAfter = msoFalse
                    .SpaceAfter = 0
                    .LineRuleWithin = msoFalse
                    .SpaceWithin = 0
                    .LineRuleWithin = msoTrue
                    .SpaceWithin = 1
                End With
            Next c
        Next r
        Exit Sub
    End If

    ' --- Regular text frame ---
    If shp.HasTextFrame Then
        Err.Clear
        Set tr = shp.TextFrame.TextRange
        With tr.ParagraphFormat
            .LineRuleBefore = msoFalse
            .SpaceBefore = 0
            .LineRuleAfter = msoFalse
            .SpaceAfter = 0
            .LineRuleWithin = msoFalse
            .SpaceWithin = 0
            .LineRuleWithin = msoTrue
            .SpaceWithin = 1
        End With
    End If

    On Error GoTo 0
End Sub


' ===== FONT PRESET ===========================================================

Public Sub RunPresetFontArial()
    SavePref "LastFont", "Arial"
    ApplyFontToDeck "Arial"
End Sub

Public Sub RunPresetFontEY()
    SavePref "LastFont", "EYInterstate Light"
    ApplyFontToDeck "EYInterstate Light"
End Sub

Public Sub RunPresetFontTimes()
    SavePref "LastFont", "Times New Roman"
    ApplyFontToDeck "Times New Roman"
End Sub

Public Sub RunPresetFontCalibri()
    SavePref "LastFont", "Calibri"
    ApplyFontToDeck "Calibri"
End Sub

Public Sub RunPresetFontRepeat()
    ApplyFontToDeck GetPref("LastFont", "Arial")
End Sub

Private Sub ApplyFontToDeck(f As String)
    Dim sld As Slide
    For Each sld In ActivePresentation.slides
        Dim shp As Shape
        For Each shp In sld.Shapes
            ApplyShapeFont shp, f
        Next shp
    Next sld
    MsgBox "Font applied: " & f, vbInformation, "Font"
End Sub

' --- Recursive font-name applier ---
Private Sub ApplyShapeFont(shp As Shape, f As String)
    On Error Resume Next

    ' --- Group ---
    If shp.Type = msoGroup Then
        Dim child As Shape
        For Each child In shp.GroupItems
            ApplyShapeFont child, f
        Next child
        Exit Sub
    End If

    ' --- Table ---
    If shp.HasTable Then
        Dim tbl As Table
        Dim r As Long, c As Long
        Set tbl = shp.Table
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                tbl.Cell(r, c).Shape.TextFrame.TextRange.Font.Name = f
            Next c
        Next r
        Exit Sub
    End If

    ' --- Regular text frame ---
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            shp.TextFrame.TextRange.Font.Name = f
        End If
    End If

    On Error GoTo 0
End Sub


' ===== NUMBER FORMATTING — WORKS ON SELECTED TEXT ============================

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
    Dim item As Variant
    Dim targets As Collection

    Set targets = SelectedTexts()
    For Each item In targets
        FormatNumbersIn item, fmt, prefix
    Next item
End Sub

' One paragraph at a time, last one first: two numbers on two lines stay two numbers.
' A number in a table is also aligned right.
Private Sub FormatNumbersIn(ByVal tr As TextRange, fmt As String, prefix As String)
    Dim i As Long
    Dim part As TextRange
    Dim cellText As String
    Dim inTable As Boolean

    inTable = SelectionIsTable()
    For i = tr.Paragraphs.Count To 1 Step -1
        Set part = LineText(tr, i)
        If Not part Is Nothing Then
            cellText = CleanNumericText(part.Text)
            If IsPlainNumber(cellText) Then
                If inTable Then part.ParagraphFormat.Alignment = ppAlignRight
                part.Text = FormatValue(CDbl(cellText), fmt, prefix)
            End If
        End If
    Next i
End Sub



' ===== DATE FORMATTING — WORKS ON SELECTED TEXT ==============================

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
    Dim item As Variant
    Dim targets As Collection

    Set targets = SelectedTexts()
    For Each item In targets
        FormatDatesIn item, fmt
    Next item
End Sub

Private Sub FormatDatesIn(ByVal tr As TextRange, fmt As String)
    Dim i As Long
    Dim part As TextRange

    For i = tr.Paragraphs.Count To 1 Step -1
        Set part = LineText(tr, i)
        If Not part Is Nothing Then
            If IsCalendarDate(part.Text) Then part.Text = Format(CDate(Trim$(part.Text)), fmt)
        End If
    Next i
End Sub



' ===== HELPERS ===============================================================

' The texts the selection stands for: the selected cells of a table, every cell of a table that is
' selected as a whole, or the selected text itself
Private Function SelectedTexts() As Collection
    Dim found As New Collection
    Dim sel As Selection
    Dim shp As Shape
    Dim r As Long, c As Long

    Set sel = ActiveWindow.Selection
    If sel.Type = ppSelectionText Then
        If sel.ShapeRange(1).HasTable Then
            AddCellTexts found, sel.ShapeRange(1).Table, True
            If found.Count = 0 Then
                If CursorCell(sel.ShapeRange(1).Table, r, c) Then _
                    found.Add sel.ShapeRange(1).Table.Cell(r, c).Shape.TextFrame.TextRange
            End If
        Else
            found.Add sel.TextRange
        End If
    ElseIf sel.Type = ppSelectionShapes Then
        For Each shp In sel.ShapeRange
            If shp.HasTable Then AddCellTexts found, shp.Table, False
        Next shp
    End If
    If found.Count = 0 Then MsgBox "Select some text, table cells or a table first.", vbExclamation, "DeckUI"
    Set SelectedTexts = found
End Function

Private Sub AddCellTexts(found As Collection, tbl As Table, ByVal selectedOnly As Boolean)
    Dim r As Long, c As Long
    Dim wanted As Boolean

    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            wanted = True
            If selectedOnly Then wanted = tbl.Cell(r, c).Selected
            If wanted Then found.Add tbl.Cell(r, c).Shape.TextFrame.TextRange
        Next c
    Next r
End Sub

' Row and column of the first selected cell, or else of the cell the cursor is in
Public Function CursorCell(tbl As Table, ByRef row As Long, ByRef col As Long) As Boolean
    Dim r As Long, c As Long
    Dim x As Single, y As Single

    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            If tbl.Cell(r, c).Selected Then
                row = r: col = c: CursorCell = True
                Exit Function
            End If
        Next c
    Next r

    ' A version that does not count the cell of a blinking cursor as selected: go by its place
    x = ActiveWindow.Selection.TextRange.BoundLeft
    y = ActiveWindow.Selection.TextRange.BoundTop
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            With tbl.Cell(r, c).Shape
                If x >= .Left And x < .Left + .Width And y >= .Top And y < .Top + .Height Then
                    row = r: col = c: CursorCell = True
                    Exit Function
                End If
            End With
        Next c
    Next r
End Function

Private Function SelectionIsTable() As Boolean
    Dim sel As Selection
    Set sel = ActiveWindow.Selection
    SelectionIsTable = True             ' selected as shapes: only tables are taken
    If sel.Type = ppSelectionText Then SelectionIsTable = sel.ShapeRange(1).HasTable
End Function

' Paragraph i without its paragraph mark; Nothing when it is empty
Private Function LineText(tr As TextRange, ByVal i As Long) As TextRange
    Dim part As TextRange
    Dim n As Long

    Set part = tr.Paragraphs(i)
    n = Len(part.Text)
    Do While n > 0
        If InStr(vbCr & vbLf & Chr(11), Mid$(part.Text, n, 1)) = 0 Then Exit Do
        n = n - 1
    Loop
    If n > 0 Then Set LineText = part.Characters(1, n)
End Function

' Every cell of a merged block gives the same text. True for all of them but the first (top left) one.
Public Function IsRepeatCell(tbl As Table, ByVal r As Long, ByVal c As Long) As Boolean
    If Not tbl.Cell(r, c).Merged Then Exit Function
    If r > 1 Then IsRepeatCell = SameCell(tbl.Cell(r, c), tbl.Cell(r - 1, c))
    If c > 1 And Not IsRepeatCell Then IsRepeatCell = SameCell(tbl.Cell(r, c), tbl.Cell(r, c - 1))
End Function

Private Function SameCell(a As Cell, b As Cell) As Boolean
    If Not b.Merged Then Exit Function
    SameCell = (Abs(a.Shape.Left - b.Shape.Left) < 0.1 And Abs(a.Shape.Top - b.Shape.Top) < 0.1)
End Function

Public Function FormatValue(val As Double, fmt As String, prefix As String) As String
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
        If InStr(vbCr & vbLf & Chr(11) & " ", Right$(t, 1)) = 0 Then Exit Do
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



' ===== PREFERENCE STORAGE ====================================================

Private Sub SavePref(key As String, val As String)
    SaveSetting "DeckUI", "Preferences", key, val
End Sub

Private Function GetPref(key As String, defaultVal As String) As String
    GetPref = GetSetting("DeckUI", "Preferences", key, defaultVal)
End Function
