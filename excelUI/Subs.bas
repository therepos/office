Sub CaseProper()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If IsText(c) Then WriteText c, StrConv(c.Value, vbProperCase), False
    Next c

    SaveSetting "ExcelUI", "Preferences", "LastSelCase", "Proper"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub CaseSentence()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If IsText(c) Then WriteText c, SentenceCase(c.Value), False
    Next c

    SaveSetting "ExcelUI", "Preferences", "LastSelCase", "Sentence"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Private Function SentenceCase(ByVal s As String) As String

    Dim i As Long
    Dim ch As String
    Dim atStart As Boolean

    atStart = True
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        Select Case ch
            Case ".", "?", "!"
                atStart = True
            Case "a" To "z"
                If atStart Then ch = UCase(ch)
                atStart = False
            Case "A" To "Z"
                If Not atStart Then ch = LCase(ch)
                atStart = False
        End Select
        Mid(s, i, 1) = ch
    Next i
    SentenceCase = s

End Function

Sub CaseUpper()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If IsText(c) Then WriteText c, UCase(c.Value), False
    Next c

    SaveSetting "ExcelUI", "Preferences", "LastSelCase", "Upper"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub CellTrim()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If IsText(c) Then WriteText c, Trim(c.Value), True
    Next c

ErrorHandler:
    EndMacro

End Sub

Sub ETLSAM()
'   Purpose: Format Identified Misstatements

    Dim rngA, rngB, rngTitle As Range
    Dim lastRow, lastCol As Long
    Dim strEGA As String
    
    lastRow = ActiveSheet.UsedRange.Row + ActiveSheet.UsedRange.Rows.Count - 1
    lastCol = ActiveSheet.UsedRange.Column + ActiveSheet.UsedRange.Columns.Count - 1
    
    Set rngTitle = ActiveSheet.Range("A2")
    Set rngA = ActiveSheet.UsedRange
    Set rngB = ActiveSheet.Range(Cells(8, 1), Cells(lastRow, lastCol))
    Set rngAmount = ActiveSheet.Range(Cells(9, lastCol), Cells(lastRow, lastCol))
    
    If Not rngTitle = "Summary of Corrected and Uncorrected Misstatements" Then
        Exit Sub
    End If
    
    'Remove blanks from range
    With rngB
        .NumberFormat = "General"
        .Value = .Value
    End With
    
    'Copy down blank cells
    rngB.Select
    With rngB
        On Error GoTo skiperror
        Selection.SpecialCells(xlCellTypeBlanks).Select
        Selection.FormulaR1C1 = "=R[-1]C"
    End With
    
skiperror:

    'Copy paste as values
    rngB.Select
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Application.CutCopyMode = False
    
    'Format amount to accounting
    rngAmount.Select
    Call FormatAccounting
    
    'Format workbook to Arial
    Call WorkbookArial
    Call WorkbookPageBreakOff
    
End Sub

Sub ETLTB()
'   Purpose: Format Aura TB Export

    Dim rngA, rngB, rngTitle, rngAccount As Range
    Dim lastRow, lastCol As Long
    Dim strEGA As String
    
    lastRow = ActiveSheet.UsedRange.Row + ActiveSheet.UsedRange.Rows.Count - 1
    lastCol = ActiveSheet.UsedRange.Column + ActiveSheet.UsedRange.Columns.Count - 1
    
    Set rngTitle = ActiveSheet.Range("A1")
    Set rngA = ActiveSheet.UsedRange
    Set rngB = ActiveSheet.Range(Cells(2, 1), Cells(lastRow, 3))
    Set rngAccount = ActiveSheet.Range(Cells(2, 5), Cells(lastRow, 5))
    
    'Check if EGA is TB
    If Not rngTitle = "FSLI No." Then
        Exit Sub
    End If
       
    'Remove blank rows
    Call SheetRemoveBlankRows
    
    'Copy down blank cells
    With rngB
        .NumberFormat = "General"
        .Value = .Value
    End With
    
    rngB.Select
    With rngB
        On Error GoTo skiperror
        Selection.SpecialCells(xlCellTypeBlanks).Select
        Selection.FormulaR1C1 = "=R[-1]C"
    End With

skiperror:

    'Copy paste as values
    rngB.Select
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Application.CutCopyMode = False
    
    'Format amount to accounting
'    rngAmount.Select
'    Call FormatAccounting
    
'    Format workbook to Arial
    Call WorkbookArial
    Call WorkbookPageBreakOff
    
    rngAccount.Select
    Call RemoveBlankRows
    
End Sub

Sub FormatAccounting()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Rng.WrapText = False
    Rng.HorizontalAlignment = xlRight
    Rng.NumberFormat = "_(#,##0_);_((#,##0);_(""-""??_);_(@_)"

    SaveSetting "ExcelUI", "Preferences", "LastSelNumber", "Accounting"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub FormatCellRed()

    On Error GoTo ErrorHandler
    
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Interior.Color = RGB(122, 24, 24)
    Rng.Font.Color = RGB(255, 255, 255)
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub FormatDateDDMMM()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Rng.WrapText = False
    Rng.HorizontalAlignment = xlCenter
    Rng.NumberFormat = "dd-mmm-yy"

ErrorHandler:
    EndMacro

End Sub

Sub FormatDateDDMMYY()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Rng.WrapText = False
    Rng.HorizontalAlignment = xlCenter
    Rng.NumberFormat = "dd/mm/yy"

ErrorHandler:
    EndMacro

End Sub

Sub FormatFontBlue()
    
    On Error GoTo ErrorHandler
    
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Font.Color = RGB(0, 112, 192)
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub FormatFontGreen()

    On Error GoTo ErrorHandler
    
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Font.Color = RGB(0, 176, 80)
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub FormatFontOrange()

    On Error GoTo ErrorHandler
    
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Font.Color = RGB(237, 125, 49)
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub FormatHighlightGreen()

    On Error GoTo ErrorHandler
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Interior.Color = RGB(204, 255, 204)
    Application.ScreenUpdating = True
    
    SaveSetting "ExcelUI", "Preferences", "LastHighlight", "Green"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro
End Sub

Sub FormatHighlightRed()

    On Error GoTo ErrorHandler
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Interior.Color = RGB(255, 204, 204)
    Application.ScreenUpdating = True
    
    SaveSetting "ExcelUI", "Preferences", "LastHighlight", "Red"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro
End Sub

Sub FormatHighlightYellow()

    On Error GoTo ErrorHandler
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Interior.Color = RGB(255, 255, 0)
    Application.ScreenUpdating = True
    
    SaveSetting "ExcelUI", "Preferences", "LastHighlight", "Yellow"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
    
ErrorHandler:
    EndMacro
End Sub

Sub FormatHighlightReset()

    On Error GoTo ErrorHandler
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Interior.Pattern = xlNone
    Rng.Font.Color = RGB(0, 0, 0)
    Application.ScreenUpdating = True
    
    SaveSetting "ExcelUI", "Preferences", "LastHighlight", "Clear"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
    
ErrorHandler:
    EndMacro
End Sub

Sub FormatTableBordersGrey()

    On Error GoTo ErrorHandler

    Dim area As Range
    Dim side As Variant

    Application.ScreenUpdating = False
    For Each area In SelectedCells().Areas
        area.Borders(xlDiagonalDown).LineStyle = xlNone
        area.Borders(xlDiagonalUp).LineStyle = xlNone
        For Each side In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            ' One column or one row has no lines inside it that way, and Excel stops on them
            If Not (side = xlInsideVertical And area.Columns.Count = 1) And _
               Not (side = xlInsideHorizontal And area.Rows.Count = 1) Then
                With area.Borders(side)
                    .LineStyle = xlContinuous
                    .ThemeColor = 1
                    .TintAndShade = -0.249946592608417
                    .Weight = xlThin
                End With
            End If
        Next side
    Next area

ErrorHandler:
    EndMacro

End Sub

Sub FormatTextToValue()

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Dim s As String
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Rng.WrapText = False
    Rng.HorizontalAlignment = xlLeft
    For Each c In Rng
        If IsText(c) Then
            ' FormulaLocal reads the text as if it was typed, so dates follow the settings of the PC
            s = Trim(Replace(c.Value, Chr(160), " "))
            If IsNumeric(s) Or IsDate(s) Or (s Like "*#%" And IsNumeric(Replace(s, "%", ""))) Then
                c.NumberFormat = "General"
                c.FormulaLocal = s
            End If
        ElseIf c.NumberFormat = "@" And Not c.HasFormula Then
            c.NumberFormat = "General"
        End If
    Next c

ErrorHandler:
    EndMacro

End Sub

Sub FormulaAbsolute()
'   Purpose: Wrap the selected numbers and formulas in ABS, or take that ABS off again

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If HasNumber(c) Then c.Formula = "=" & ToggleWrap(FormulaBody(c), "ABS(", ")")
    Next c

    Rng.WrapText = False
    Rng.HorizontalAlignment = xlRight
    Rng.NumberFormat = "_(#,##0_);_((#,##0);_(""-""??_);_(@_)"

    SaveSetting "ExcelUI", "Preferences", "LastSelNumber", "Absolute"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub FormulaReverseSign()
'   Purpose: Change the sign of the selected numbers and formulas

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If HasNumber(c) Then c.Formula = "=" & Negate(FormulaBody(c))
    Next c

    Rng.WrapText = False
    Rng.HorizontalAlignment = xlRight
    Rng.NumberFormat = "_(#,##0_);_((#,##0);_(""-""??_);_(@_)"

    SaveSetting "ExcelUI", "Preferences", "LastSelNumber", "Reverse Sign"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub FormulaRound()
'   Purpose: Wrap the selected numbers and formulas in ROUNDDOWN, or take that ROUNDDOWN off again

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If HasNumber(c) Then c.Formula = "=" & ToggleWrap(FormulaBody(c), "ROUNDDOWN(", ",0)")
    Next c

    Rng.WrapText = False
    Rng.HorizontalAlignment = xlRight
    Rng.NumberFormat = "_(#,##0_);_((#,##0);_(""-""??_);_(@_)"

    SaveSetting "ExcelUI", "Preferences", "LastSelNumber", "Round"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub FormulaThousands()
'   Purpose: Show the selected numbers and formulas in thousands

    On Error GoTo ErrorHandler

    Dim Rng As Range
    Dim c As Range
    Set Rng = XRELEVANTAREA(SelectedCells())
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each c In Rng
        If HasNumber(c) Then c.Formula = "=" & "ROUND((" & FormulaBody(c) & ")/1000,0)"
    Next c

    Rng.WrapText = False
    Rng.HorizontalAlignment = xlRight
    Rng.NumberFormat = "_(#,##0_);_((#,##0);_(""-""??_);_(@_)"

    SaveSetting "ExcelUI", "Preferences", "LastSelNumber", "Thousands"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub FormulaToValue()

    On Error GoTo ErrorHandler

    Dim picked As Range
    Dim Rng As Range
    Dim area As Range

    Set picked = SelectedCells()
    Set Rng = XRELEVANTAREA(picked)
    If Rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    ' With a filter on, copying takes the visible rows only and would paste them over the hidden ones.
    ' So each visible block goes on its own, and hidden rows stay as they are
    If IsFiltered(picked.Worksheet) And Rng.CountLarge > 1 Then Set Rng = Rng.SpecialCells(xlCellTypeVisible)
    For Each area In Rng.Areas
        area.Copy
        area.PasteSpecial Paste:=xlPasteValues
    Next area
    Application.CutCopyMode = False
    picked.Select

ErrorHandler:
    EndMacro

End Sub

Sub InsertArrowDown()

    On Error GoTo ErrorHandler
    
    Dim X1 As Long
    Dim X2 As Long
    Dim Y1 As Long
    Dim Y2 As Long
    
    Dim Line1 As Shape
    
    Dim mX1 As Long
    Dim mY1 As Long
    Dim mX2 As Long
    Dim mY2 As Long
    
    Dim Line2 As Shape
    
    Dim lCell As Range
    
    Set lCell = Selection.Cells(Selection.Rows.Count, Selection.Columns.Count) 'Last Cell
        
    Application.ScreenUpdating = False
    
    With Selection
        X1 = .Left + 10
        Y1 = .Top
    End With
        
    With lCell
        X2 = .Left + 10
        Y2 = .Top + .Height - 1.5
    End With
        
    With ActiveSheet.Shapes
        Set Line1 = .AddLine(X1, Y1, X2, Y2)
        Line1.Line.Weight = 0.5
        Line1.Line.BeginArrowheadStyle = msoArrowheadNone
        Line1.Line.EndArrowheadStyle = msoArrowheadTriangle
        Line1.Line.EndArrowheadWidth = msoArrowheadWidthMedium
        Line1.Line.EndArrowheadLength = msoArrowheadLengthMedium
        Line1.Line.ForeColor.RGB = RGB(0, 0, 0)
    End With
    
    With lCell
        mX1 = .Left + .Width / 2 - 4
        mX2 = .Left + .Width / 2 + 4
        mY1 = .Top + .Height - 1
        mY2 = .Top + .Height - 1
    End With
    
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub InsertBlankSheet()

    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim sheetName As String
    Dim n As Long

    sheetName = "SourceData >>>"
    n = 1
    Do While SheetExists(sheetName)
        n = n + 1
        sheetName = "SourceData >>> (" & n & ")"
    Loop

    Set ws = ActiveWorkbook.Worksheets.Add
    ws.Name = sheetName
    ws.Tab.ColorIndex = 1

    With ws.Cells.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.249977111117893
        .PatternTintAndShade = 0
    End With
    ws.Range("B2").Value = "Intentionally left blank"
    ws.Range("B2").Font.Italic = True
    ws.Range("B2").Select

ErrorHandler:
    EndMacro

End Sub

Sub InsertColumnWidth()

    On Error GoTo ErrorHandler

    Dim area As Range
    Dim col As Range

    ' The width as a value: a formula that points to its own cell is a circular reference
    Application.ScreenUpdating = False
    For Each area In SelectedCells().Areas
        For Each col In area.Columns
            col.Value = col.ColumnWidth
        Next col
        area.WrapText = False
        area.HorizontalAlignment = xlRight
        area.NumberFormat = "_(#,##0.0_);_((#,##0.0);_(""-""??_);_(@_)"
    Next area

ErrorHandler:
    EndMacro

End Sub

Sub InsertCrossReference()

    On Error GoTo ErrorHandler

    Call XHYPERACTIVE(SelectedCells())

ErrorHandler:
    EndMacro

End Sub

Sub InsertTimestamp()

    On Error GoTo ErrorHandler
    
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Value = Now
    Rng.NumberFormat = "dd-mmm-yy"
    Rng.HorizontalAlignment = xlCenter
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub InsertWorkdone()

    On Error GoTo ErrorHandler
    
    Dim Rng As Range
    Set Rng = SelectedCells()
    
    Application.ScreenUpdating = False
    Rng.Value = "Keys to Workdone:"
    Rng.Font.Bold = True
    Rng.Offset(1, 0) = "TB"
    Rng.Offset(1, 1) = ": Agreed to current year trial balance."
    Rng.Offset(2, 0) = "PY"
    Rng.Offset(2, 1) = ": Agreed to prior year audited balance."
    Rng.Offset(3, 0) = "imm"
    Rng.Offset(3, 1) = ": Immaterial (below SUM), suggest to leave."
    Rng.Offset(4, 0) = "^"
    Rng.Offset(4, 1) = ": Casted."
    Rng.Offset(5, 0) = "Cal"
    Rng.Offset(5, 1) = ": Calculation checked."
    Rng.Offset(1, 0).Characters(1, 3).Font.Color = RGB(0, 112, 192)
    Rng.Offset(2, 0).Characters(1, 3).Font.Color = RGB(255, 51, 0)
    Rng.Offset(3, 0).Characters(1, 3).Font.Color = RGB(0, 176, 80)
    Rng.Offset(4, 0).Characters(1, 3).Font.Color = RGB(0, 176, 80)
    Rng.Offset(5, 0).Characters(1, 3).Font.Color = RGB(0, 176, 80)
    Rng.Offset(1, 0).Characters(1, 3).Font.Bold = True
    Rng.Offset(2, 0).Characters(1, 3).Font.Bold = True
    Rng.Offset(3, 0).Characters(1, 3).Font.Bold = True
    Rng.Offset(4, 0).Characters(1, 3).Font.Bold = True
    Rng.Offset(5, 0).Characters(1, 3).Font.Bold = True
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub RemoveBlankCells()
'   Purpose: Remove blank cells in selection

    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
        
    If Selection.Cells.Count > 1 Then
        Selection.SpecialCells(xlCellTypeBlanks).Select
        Selection.Delete Shift:=xlUp
    Else
        If Application.WorksheetFunction.CountA(Selection) = 0 Then
            Selection.Delete Shift:=xlUp
        End If
    End If
    
    Selection.Cells(1, 1).Select
    
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro

End Sub

Sub RemoveBlankRows()
'   Purpose: Remove blank rows in selection

    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
        
    If Selection.Cells.Count > 1 Then
        Selection.SpecialCells(xlCellTypeBlanks).Select
        Selection.EntireRow.Delete
    Else
        If Application.WorksheetFunction.CountA(Selection) = 0 Then
            Selection.EntireRow.Delete
        End If
    End If
    
    Selection.Cells(1, 1).Select
    
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetColumnsFS()

    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    Application.ScreenUpdating = False
    Columns.ColumnWidth = 11
    Columns("A").ColumnWidth = 1
    Columns("B").ColumnWidth = 45
    Columns("C").ColumnWidth = 5
    Columns("D").ColumnWidth = 11
    Columns("E").ColumnWidth = 11
    Columns("F").ColumnWidth = 11
    Columns("G").ColumnWidth = 11
    Columns("H").ColumnWidth = 11
    Columns("I").ColumnWidth = 11
    Columns("J").ColumnWidth = 11
    Columns("K").ColumnWidth = 11
    Application.ScreenUpdating = True

ErrorHandler:
    EndMacro
    
End Sub

Sub SheetColumnsNTA4X()

    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ActiveSheet

    Application.ScreenUpdating = False
    Columns.ColumnWidth = 11
    Columns("A").ColumnWidth = 1
    Columns("B").ColumnWidth = 5
    Columns("C").ColumnWidth = 45
    Columns("D").ColumnWidth = 11
    Columns("E").ColumnWidth = 11
    Columns("F").ColumnWidth = 11
    Columns("G").ColumnWidth = 11
    Columns("H").ColumnWidth = 11
    Columns("I").ColumnWidth = 11
    Columns("J").ColumnWidth = 11
    Columns("K").ColumnWidth = 11
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetColumnsWP()

    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    Application.ScreenUpdating = False
    Columns.ColumnWidth = 12
    Columns("A").ColumnWidth = 3
    Columns("B").ColumnWidth = 5
    Columns("C").ColumnWidth = 12
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetFontArial()

    On Error GoTo ErrorHandler

    SetSheetFont "Arial", 8
    SaveSetting "ExcelUI", "Preferences", "LastShFont", "Arial"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub SheetFontEY()

    On Error GoTo ErrorHandler

    SetSheetFont "EYInterstate Light", 8
    SaveSetting "ExcelUI", "Preferences", "LastShFont", "EY"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub SheetFontSize8()

    On Error GoTo ErrorHandler

    SetSheetFont "", 8
    SaveSetting "ExcelUI", "Preferences", "LastShFontSize", "8"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub SheetFontSize9()

    On Error GoTo ErrorHandler

    SetSheetFont "", 9
    SaveSetting "ExcelUI", "Preferences", "LastShFontSize", "9"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub SheetFontSize10()

    On Error GoTo ErrorHandler

    SetSheetFont "", 10
    SaveSetting "ExcelUI", "Preferences", "LastShFontSize", "10"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub SheetFontSize11()

    On Error GoTo ErrorHandler

    SetSheetFont "", 11
    SaveSetting "ExcelUI", "Preferences", "LastShFontSize", "11"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub SheetFormulaToValue()

    On Error GoTo ErrorHandler

    Dim picked As Object

    If IsFiltered(ActiveSheet) Then
        MsgBox "Clear the filter on this sheet first: the hidden rows would get wrong values.", vbExclamation, "ExcelUI"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Set picked = Selection
    ActiveSheet.UsedRange.Copy
    ActiveSheet.UsedRange.PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    picked.Select

ErrorHandler:
    EndMacro

End Sub

Sub SheetPageBreakOff()

    On Error GoTo ErrorHandler
    
    ActiveSheet.DisplayPageBreaks = False
    ActiveSheet.Activate
    ActiveWindow.DisplayGridlines = False
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetRemoveBlankRows()

    On Error GoTo ErrorHandler
    
    Dim SourceRange As Range
    Dim EntireRow As Range
    Set SourceRange = Application.ActiveSheet.UsedRange
    
    Application.ScreenUpdating = False
    If Not (SourceRange Is Nothing) Then
        For i = SourceRange.Rows.Count To 1 Step -1
            Set EntireRow = SourceRange.Cells(i, 1).EntireRow
            If Application.WorksheetFunction.CountA(EntireRow) = 0 Then
                EntireRow.Delete
            End If
        Next
    End If
    Application.ScreenUpdating = True
    
ErrorHandler:
    EndMacro
        
End Sub

Sub SheetResetComments()
    
    On Error GoTo ErrorHandler
    
    Dim pComment As Comment
    For Each pComment In Application.ActiveSheet.Comments
       pComment.Shape.Top = pComment.Parent.Top + 5
       pComment.Shape.Left = pComment.Parent.Offset(0, 1).Left + 5
    Next
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetTabBlack()

    On Error GoTo ErrorHandler
    
    Dim ws As Object

    For Each ws In ActiveWindow.SelectedSheets
         ws.Tab.ColorIndex = 1
    Next ws
    
    SaveSetting "ExcelUI", "Preferences", "LastShTab", "Black"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetTabGreen()

    On Error GoTo ErrorHandler
    
    Dim ws As Object

    For Each ws In ActiveWindow.SelectedSheets
         ws.Tab.ColorIndex = 35
    Next ws
    
    SaveSetting "ExcelUI", "Preferences", "LastShTab", "Green"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
    
ErrorHandler:
    EndMacro

End Sub

Sub SheetTabRed()

    On Error GoTo ErrorHandler
    
    Dim ws As Object

    For Each ws In ActiveWindow.SelectedSheets
         ws.Tab.ColorIndex = 38
    Next ws
    
    SaveSetting "ExcelUI", "Preferences", "LastShTab", "Red"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetTabReset()

    On Error GoTo ErrorHandler
    
    Dim ws As Object

    For Each ws In ActiveWindow.SelectedSheets
         ws.Tab.ColorIndex = xlColorIndexNone
    Next ws
    
    SaveSetting "ExcelUI", "Preferences", "LastShTab", "Reset"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
    
ErrorHandler:
    EndMacro
    
End Sub

Sub SheetTabYellow()

    On Error GoTo ErrorHandler
    
    Dim ws As Object

    For Each ws In ActiveWindow.SelectedSheets
         ws.Tab.ColorIndex = 6
    Next ws
    
    SaveSetting "ExcelUI", "Preferences", "LastShTab", "Yellow"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate
        
ErrorHandler:
    EndMacro

End Sub

Sub UnhideSheets()

    On Error GoTo ErrorHandler

    Dim sh As Object
    For Each sh In ActiveWorkbook.Sheets: sh.Visible = xlSheetVisible: Next sh

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookArial()

    On Error GoTo ErrorHandler

    SetWorkbookFont "Arial", 8
    SaveSetting "ExcelUI", "Preferences", "LastWbFont", "Arial"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookEY()

    On Error GoTo ErrorHandler

    SetWorkbookFont "EYInterstate Light", 8
    SaveSetting "ExcelUI", "Preferences", "LastWbFont", "EY"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookPageBreakOff()

    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim sourceSheet As Object
    Set sourceSheet = ActiveSheet

    Application.ScreenUpdating = False
    For Each ws In Worksheets
        ' A hidden sheet cannot be shown in the window, and gridlines are a setting of the window
        If Not ws.ProtectContents Then ws.DisplayPageBreaks = False
        If ws.Visible = xlSheetVisible Then
            ws.Activate
            ActiveWindow.DisplayGridlines = False
        End If
    Next ws
    sourceSheet.Activate

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookFontSize8()

    On Error GoTo ErrorHandler

    SetWorkbookFont "", 8
    SaveSetting "ExcelUI", "Preferences", "LastWbFontSize", "8"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookFontSize9()

    On Error GoTo ErrorHandler

    SetWorkbookFont "", 9
    SaveSetting "ExcelUI", "Preferences", "LastWbFontSize", "9"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookFontSize10()

    On Error GoTo ErrorHandler

    SetWorkbookFont "", 10
    SaveSetting "ExcelUI", "Preferences", "LastWbFontSize", "10"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub WorkbookFontSize11()

    On Error GoTo ErrorHandler

    SetWorkbookFont "", 11
    SaveSetting "ExcelUI", "Preferences", "LastWbFontSize", "11"
    If Not RibbonUI Is Nothing Then RibbonUI.Invalidate

ErrorHandler:
    EndMacro

End Sub

Sub RunFormatHighlightRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastHighlight", "Green")
    Select Case last
        Case "Green":  FormatHighlightGreen
        Case "Red":    FormatHighlightRed
        Case "Yellow": FormatHighlightYellow
        Case Else:     FormatHighlightReset
    End Select
End Sub

Sub RunWorkbookFontRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastWbFont", "Arial")
    Select Case last
        Case "Arial": WorkbookArial
        Case "EY":    WorkbookEY
    End Select
End Sub

Sub RunWorkbookFontSizeRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastWbFontSize", "10")
    Select Case last
        Case "8":  WorkbookFontSize8
        Case "9":  WorkbookFontSize9
        Case "10": WorkbookFontSize10
        Case "11": WorkbookFontSize11
    End Select
End Sub

Sub RunSheetFontRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastShFont", "Arial")
    Select Case last
        Case "Arial": SheetFontArial
        Case "EY":    SheetFontEY
    End Select
End Sub

Sub RunSheetFontSizeRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastShFontSize", "10")
    Select Case last
        Case "8":  SheetFontSize8
        Case "9":  SheetFontSize9
        Case "10": SheetFontSize10
        Case "11": SheetFontSize11
    End Select
End Sub

Sub RunSheetTabRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastShTab", "Green")
    Select Case last
        Case "Green":  SheetTabGreen
        Case "Red":    SheetTabRed
        Case "Yellow": SheetTabYellow
        Case Else:     SheetTabReset
    End Select
End Sub

Sub RunSelNumberRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastSelNumber", "Accounting")
    Select Case last
        Case "Accounting":   FormatAccounting
        Case "Round":        FormulaRound
        Case "Absolute":     FormulaAbsolute
        Case "Reverse Sign": FormulaReverseSign
    End Select
End Sub

Sub RunSelCaseRepeat()
    Dim last As String
    last = GetSetting("ExcelUI", "Preferences", "LastSelCase", "Proper")
    Select Case last
        Case "Proper":   CaseProper
        Case "Upper":    CaseUpper
        Case "Sentence": CaseSentence
    End Select
End Sub

'===== Helpers =====

' Every macro ends here, also after an error: Err still holds it
Private Sub EndMacro()
    Dim problem As String
    If Err.Number <> 0 Then problem = Err.Description
    Application.ScreenUpdating = True
    If Len(problem) > 0 Then MsgBox problem, vbExclamation, "ExcelUI"
End Sub

Private Function SelectedCells() As Range
    If TypeName(Selection) <> "Range" Then Err.Raise vbObjectError + 513, "ExcelUI", "Select one or more cells first."
    Set SelectedCells = Selection
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim sh As Object
    For Each sh In ActiveWorkbook.Sheets
        If StrComp(sh.Name, sheetName, vbTextCompare) = 0 Then SheetExists = True
    Next sh
End Function

' True when a filter hides rows: of the sheet itself or of a table on it
Private Function IsFiltered(ws As Object) As Boolean
    Dim lo As ListObject
    IsFiltered = ws.FilterMode
    For Each lo In ws.ListObjects
        If Not lo.AutoFilter Is Nothing Then
            If lo.AutoFilter.FilterMode Then IsFiltered = True
        End If
    Next lo
End Function

' Typed text: not a formula, number, date or error
Private Function IsText(c As Range) As Boolean
    If c.HasFormula Then Exit Function
    IsText = (VarType(c.Value) = vbString)
End Function

' Puts changed text back and keeps it text: Excel would turn 007 into 7 and 1-2 into a date.
' With numbersAllowed, text that is a plain number (" 1,230") becomes that number.
Private Sub WriteText(c As Range, ByVal s As String, ByVal numbersAllowed As Boolean)
    Dim nf As String

    If s = c.Value Then Exit Sub
    If numbersAllowed And IsNumeric(s) And Len(s) <= 15 Then
        If Not (s Like "0#*") And Not (s Like "*[!0-9.,+-]*") Then
            c.Value = s
            Exit Sub
        End If
    End If
    nf = c.NumberFormat
    If nf = "@" Then
        c.Value = s
    ElseIf InStr("=+-@'", Left(s & " ", 1)) > 0 Or c.PrefixCharacter = "'" Then
        c.Value = "'" & s
    Else
        c.Value = s
        If VarType(c.Value) <> vbString And Len(s) > 0 Then
            c.NumberFormat = nf
            c.Value = "'" & s
        End If
    End If
End Sub

' Cells the formula macros work on: a number, or a formula that is not part of an array
Private Function HasNumber(c As Range) As Boolean
    If c.HasFormula Then
        HasNumber = Not c.HasArray
    Else
        HasNumber = (VarType(c.Value) = vbDouble Or VarType(c.Value) = vbCurrency)
    End If
End Function

' The formula without its =, or the number the way a formula writes it (a point, whatever the PC uses)
Private Function FormulaBody(c As Range) As String
    If c.HasFormula Then
        FormulaBody = Mid(c.Formula, 2)
    Else
        FormulaBody = Trim(Str(c.Value))
    End If
End Function

' head & f & tail, or f without them when they already go around all of it
Private Function ToggleWrap(ByVal f As String, ByVal head As String, ByVal tail As String) As String
    Dim inner As String

    ToggleWrap = head & f & tail
    If Len(f) <= Len(head) + Len(tail) Then Exit Function
    If UCase(Left(f, Len(head))) <> head Or Right(f, Len(tail)) <> tail Then Exit Function
    inner = Mid(f, Len(head) + 1, Len(f) - Len(head) - Len(tail))
    ' ABS(A1)+ABS(B1) starts and ends the same way, but its first bracket closes in the middle
    If ClosingBracket(f, Len(head)) = Len(f) Then ToggleWrap = inner
End Function

' f with the other sign: -(A1+B1) for A1+B1, and back
Private Function Negate(ByVal f As String) As String
    If Left(f, 2) = "-(" Then
        If ClosingBracket(f, 2) = Len(f) Then
            Negate = Mid(f, 3, Len(f) - 3)
            Exit Function
        End If
    End If
    If Left(f, 1) = "-" And IsProduct(Mid(f, 2)) Then
        Negate = Mid(f, 2)
    ElseIf IsProduct(f) Then
        Negate = "-" & f
    Else
        Negate = "-(" & f & ")"
    End If
End Function

' True when a minus in front of f changes the sign of all of it: no + - ^ & = < > or space outside brackets
Private Function IsProduct(ByVal f As String) As Boolean
    Dim i As Long, depth As Long
    Dim ch As String, quote As String

    For i = 1 To Len(f)
        ch = Mid(f, i, 1)
        If Len(quote) > 0 Then
            If ch = quote Then quote = ""
        Else
            Select Case ch
                Case """", "'": quote = ch
                Case "(", "[", "{": depth = depth + 1
                Case ")", "]", "}": depth = depth - 1
                Case "+", "-", "^", "&", "=", "<", ">", " "
                    If depth = 0 Then Exit Function
            End Select
        End If
    Next i
    IsProduct = True
End Function

' Position of the bracket that closes the one at openAt; brackets in quotes do not count
Private Function ClosingBracket(ByVal f As String, ByVal openAt As Long) As Long
    Dim i As Long, depth As Long
    Dim ch As String, quote As String

    For i = openAt To Len(f)
        ch = Mid(f, i, 1)
        If Len(quote) > 0 Then
            If ch = quote Then quote = ""
        ElseIf ch = """" Or ch = "'" Then
            quote = ch
        ElseIf ch = "(" Then
            depth = depth + 1
        ElseIf ch = ")" Then
            depth = depth - 1
            If depth = 0 Then
                ClosingBracket = i
                Exit Function
            End If
        End If
    Next i
End Function

' Font and size of the active sheet; an empty font name keeps the font
Private Sub SetSheetFont(ByVal fontName As String, ByVal fontSize As Double)
    If ActiveSheet.ProtectContents Then Err.Raise vbObjectError + 514, "ExcelUI", "This sheet is protected. Unprotect it first."
    Application.ScreenUpdating = False
    If Len(fontName) > 0 Then ActiveSheet.Cells.Font.Name = fontName
    ActiveSheet.Cells.Font.Size = fontSize
    ActiveWindow.Zoom = 100
End Sub

' The same for every sheet that is not protected. Hidden sheets get the font too, but no zoom: that is
' a setting of the window, and a hidden sheet cannot be shown in it
Private Sub SetWorkbookFont(ByVal fontName As String, ByVal fontSize As Double)
    Dim ws As Worksheet
    Dim sourceSheet As Object
    Dim skipped As Long

    Set sourceSheet = ActiveSheet
    Application.ScreenUpdating = False
    For Each ws In ActiveWorkbook.Worksheets
        If ws.ProtectContents Then
            skipped = skipped + 1
        Else
            If Len(fontName) > 0 Then ws.Cells.Font.Name = fontName
            ws.Cells.Font.Size = fontSize
            If Len(fontName) > 0 And ws.Visible = xlSheetVisible Then
                ws.Activate
                ActiveWindow.Zoom = 100
            End If
        End If
    Next ws
    sourceSheet.Activate
    If skipped > 0 Then MsgBox skipped & " protected sheet(s) left as they are.", vbInformation, "ExcelUI"
End Sub
