Option Explicit

' 1 cm = 28.3464567 points (PPT has no built-in CentimetersToPoints)
Private Function CmToPt(cm As Double) As Double
    CmToPt = cm * 28.3464567
End Function

' =============================================================================
' MODULE: SubTable
' Purpose: Table-specific operations for PowerPoint (formulas, borders, margins)
'          Requires cursor/selection to be inside a table.
'
' Contents:
'   - SelSumColumn / SelAverageColumn / SelCountColumn
'   - SelTableBorder
'   - SelTableMargin
'   - DeckTableMargin
' =============================================================================


' ===== FORMULAS ==============================================================

Public Sub SelSumColumn()
    InsertTableFormula "SUM"
End Sub

Public Sub SelAverageColumn()
    InsertTableFormula "AVERAGE"
End Sub

Public Sub SelCountColumn()
    InsertTableFormula "COUNT"
End Sub

Private Sub InsertTableFormula(funcName As String)

    Dim sel As Selection
    Dim shp As Shape
    Dim tbl As Table
    Dim targetRow As Long
    Dim targetCol As Long
    Dim r As Long
    Dim cellText As String
    Dim rawText As String
    Dim total As Double
    Dim cnt As Long
    Dim finalVal As Double
    
    ' Format detection
    Dim hasDecimal As Boolean
    Dim hasComma As Boolean
    Dim hasDollar As Boolean
    
    Set sel = ActiveWindow.Selection

    If sel.Type <> ppSelectionText Then
        MsgBox "Please click inside a table cell, then run this command.", vbExclamation
        Exit Sub
    End If

    Set shp = sel.ShapeRange(1)

    If Not shp.HasTable Then
        MsgBox "Please place your cursor inside a table cell.", vbExclamation
        Exit Sub
    End If

    Set tbl = shp.Table

    ' The first selected cell gets the result
    If Not CursorCell(tbl, targetRow, targetCol) Then
        MsgBox "Could not determine the active cell.", vbExclamation
        Exit Sub
    End If

    ' Calculate from rows above and detect format
    total = 0
    cnt = 0
    hasDecimal = False
    hasComma = False
    hasDollar = False

    For r = 1 To targetRow - 1
        If Not IsRepeatCell(tbl, r, targetCol) Then
            rawText = tbl.Cell(r, targetCol).Shape.TextFrame.TextRange.Text
            cellText = CleanNumericText(rawText)
            If IsPlainNumber(cellText) Then
                ' The numbers give the format, not the headers and other text
                If InStr(rawText, ".") > 0 Then hasDecimal = True
                If InStr(rawText, ",") > 0 Then hasComma = True
                If InStr(rawText, "$") > 0 Then hasDollar = True
                total = total + CDbl(cellText)
                cnt = cnt + 1
            End If
        End If
    Next r

    ' Calculate result
    Select Case UCase(funcName)
        Case "SUM"
            finalVal = total
        Case "AVERAGE"
            If cnt > 0 Then
                finalVal = total / cnt
                If finalVal <> Int(finalVal) Then hasDecimal = True
            Else
                finalVal = 0
            End If
        Case "COUNT"
            finalVal = cnt
            hasDecimal = False          ' a count is no amount
            hasDollar = False
    End Select

    ' Build format string based on detected format
    Dim fmt As String
    Dim prefix As String
    
    If hasComma And hasDecimal Then
        fmt = "#,##0.00"
    ElseIf hasComma Then
        fmt = "#,##0"
    ElseIf hasDecimal Then
        fmt = "0.00"
    Else
        fmt = "0"
    End If
    
    If hasDollar Then
        prefix = "$"
    Else
        prefix = ""
    End If

    ' Write formatted result
    tbl.Cell(targetRow, targetCol).Shape.TextFrame.TextRange.Text = FormatValue(finalVal, fmt, prefix)

End Sub


' ===== BORDERS ===============================================================

Sub SelTableBorder()

    Dim sel As Selection
    Dim shp As Shape
    Dim tbl As Table
    Dim r As Long, c As Long
    Dim cel As Cell
    Dim bdr As Long

    Set sel = ActiveWindow.Selection

    If sel.Type < ppSelectionShapes Then
        MsgBox "Please select a table shape.", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    Set shp = sel.ShapeRange(1)
    On Error GoTo 0

    If shp Is Nothing Then
        MsgBox "Please select a table shape.", vbExclamation
        Exit Sub
    End If

    If Not shp.HasTable Then
        MsgBox "The selected shape is not a table.", vbExclamation
        Exit Sub
    End If

    Set tbl = shp.Table

    On Error Resume Next
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            Set cel = tbl.Cell(r, c)
            For bdr = ppBorderTop To ppBorderRight
                With cel.Borders(bdr)
                    .ForeColor.RGB = RGB(0, 0, 0)
                    .Weight = 0.5
                    .Visible = msoTrue
                    .DashStyle = msoLineSolid
                End With
            Next bdr
            ' Hide diagonals
            cel.Borders(ppBorderDiagonalDown).Visible = msoFalse
            cel.Borders(ppBorderDiagonalUp).Visible = msoFalse
        Next c
    Next r
    On Error GoTo 0

End Sub


' ===== MARGINS — SELECTED TABLE ==============================================

Sub SelTableMargin()

    Const PAD_TOP_CM As Double = 0.05
    Const PAD_BOTTOM_CM As Double = 0.05
    Const PAD_LEFT_CM As Double = 0.19
    Const PAD_RIGHT_CM As Double = 0.19

    Dim sel As Selection
    Dim shp As Shape
    Dim tbl As Table
    Dim r As Long, c As Long

    Set sel = ActiveWindow.Selection

    If sel.Type < ppSelectionShapes Then
        MsgBox "Please select a table shape.", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    Set shp = sel.ShapeRange(1)
    On Error GoTo 0

    If shp Is Nothing Then
        MsgBox "Please select a table shape.", vbExclamation
        Exit Sub
    End If

    If Not shp.HasTable Then
        MsgBox "The selected shape is not a table.", vbExclamation
        Exit Sub
    End If

    Set tbl = shp.Table

    On Error Resume Next
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            With tbl.Cell(r, c).Shape.TextFrame2
                .MarginTop = CmToPt(PAD_TOP_CM)
                .MarginBottom = CmToPt(PAD_BOTTOM_CM)
                .MarginLeft = CmToPt(PAD_LEFT_CM)
                .MarginRight = CmToPt(PAD_RIGHT_CM)
            End With
        Next c
    Next r
    On Error GoTo 0

End Sub


' ===== MARGINS — ALL TABLES IN PRESENTATION ==================================

Sub DeckTableMargin()

    Dim sld As Slide
    Dim shp As Shape
    Dim tbl As Table
    Dim r As Long, c As Long

    On Error Resume Next
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            If shp.HasTable Then
                Set tbl = shp.Table
                For r = 1 To tbl.Rows.Count
                    For c = 1 To tbl.Columns.Count
                        With tbl.Cell(r, c).Shape.TextFrame2
                            .MarginTop = CmToPt(0.1)
                            .MarginBottom = CmToPt(0.1)
                            .MarginLeft = CmToPt(0.19)
                            .MarginRight = CmToPt(0.19)
                        End With
                    Next c
                Next r
            End If
        Next shp
    Next sld
    On Error GoTo 0

End Sub
