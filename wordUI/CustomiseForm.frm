VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CustomiseForm
   Caption         =   "Customise format"
   ClientHeight    =   6640
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9600
   StartUpPosition =   1  'CenterOwner
   TypeInfoVer     =   1
End
Attribute VB_Name = "CustomiseForm"
Attribute VB_Base = "0{5B1F6A7E-3C0D-4E0B-9A57-6D2C41B7E9A1}{A94D2E63-7F18-4B52-8C36-0E5D93F1C7B8}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' =============================================================================
' FORM: CustomiseForm
' Purpose: The format of the document: one row per part (size, font, line spacing).
'          Used by DocCustomise in SubCustomise, which also explains the Choices text.
' Note:    The build makes an empty form from the lines at the top; the controls are
'          put on it here. Sizes are in points.
' =============================================================================

Private Const FORM_WIDTH As Single = 480
Private Const FORM_HEIGHT As Single = 332
Private Const ROW_TOP As Single = 84
Private Const ROW_HEIGHT As Single = 30
Private Const LAST_ROW As Long = 5
Private Const MIXED As String = "Mixed"

Private WithEvents m_useSize As MSForms.CheckBox
Private WithEvents m_useFont As MSForms.CheckBox
Private WithEvents m_useGap As MSForms.CheckBox
Private WithEvents m_allFonts As MSForms.ComboBox
Private WithEvents m_cancel As MSForms.CommandButton
Private WithEvents m_once As MSForms.CommandButton
Private WithEvents m_save As MSForms.CommandButton
Private m_noGaps As Object
Private m_margins As Object
Private m_rows(0 To LAST_ROW) As FormatRow
Private m_filling As Boolean            ' the code sets the lists, not the user
Private m_confirmed As Boolean
Private m_toSave As Boolean

' True when it was closed with one of the two Apply buttons
Public Property Get Confirmed() As Boolean
    Confirmed = m_confirmed
End Property

' True for Save and apply
Public Property Get ToSave() As Boolean
    ToSave = m_toSave
End Property

Public Property Get Choices() As String
    Dim i As Long
    For i = 0 To LAST_ROW
        Choices = Choices & m_rows(i).Choices & ";"
    Next i
    Choices = Choices & Digit(m_useSize) & "|" & Digit(m_useFont) & "|" & Digit(m_useGap) & "|" & _
              Digit(m_noGaps) & "|" & Digit(m_margins)
End Property

Public Property Let Choices(ByVal saved As String)
    Dim parts As Variant, ticks As Variant
    Dim i As Long

    parts = Split(saved, ";")
    ticks = Split(parts(LAST_ROW + 1), "|")
    For i = 0 To LAST_ROW
        m_rows(i).Choices = parts(i)
    Next i
    m_useSize.Value = (ticks(0) = "1")
    m_useFont.Value = (ticks(1) = "1")
    m_useGap.Value = (ticks(2) = "1")
    m_noGaps.Value = (ticks(3) = "1")
    m_margins.Value = (ticks(4) = "1")
    ShowColumns
End Property

Private Function Digit(box As Object) As String
    Digit = IIf(box.Value, "1", "0")
End Function

Private Sub UserForm_Initialize()
    Dim c As Object
    Dim heads As Variant, lefts As Variant, titles As Variant, notes As Variant
    Dim i As Long

    Me.Width = FORM_WIDTH + Me.Width - Me.InsideWidth
    Me.Height = FORM_HEIGHT + Me.Height - Me.InsideHeight
    m_filling = True

    Set c = AddFormControl(Me, "Label", 12, 13, 50, 13)
    c.Caption = "Change:"
    c.Font.Bold = True
    Set m_useSize = AddTick("Size", 64, 10, 50)
    Set m_useFont = AddTick("Font", 118, 10, 50)
    Set m_useGap = AddTick("Line spacing", 172, 10, 86)
    Set c = AddFormControl(Me, "Label", 268, 13, 180, 13)
    c.Caption = "Unticked stays as it is"
    c.ForeColor = RGB(96, 96, 96)

    heads = Array("Part", "Size", "Font", "Line spacing")
    lefts = Array(12, 164, 262, 390)
    For i = 0 To 3
        Set c = AddFormControl(Me, "Label", lefts(i), 36, 80, 13)
        c.Caption = heads(i)
        c.ForeColor = RGB(96, 96, 96)
    Next i

    Set c = AddFormControl(Me, "Label", 12, 57, 146, 13)
    c.Caption = "Whole document"
    c.Font.Bold = True
    Set c = AddFormControl(Me, "ComboBox", 262, 54, 118, 18)
    For i = 0 To 4                  ' the same order as in FormatRow
        c.AddItem Array("Keep", "Arial", "EYInterstate Light", "Times New Roman", "Calibri")(i)
    Next i
    c.AddItem MIXED
    c.Style = 2                     ' a choice from the list only
    c.ControlTipText = "The same font in every row below"
    Set m_allFonts = c

    titles = Array("Headings", "Body text", "Tables", "Headers and footers", "Footnotes", "Text boxes")
    notes = Array("Levels 1, 2, 3 or deeper", "All that is not a heading", "", "", "And endnotes", "")
    For i = 0 To LAST_ROW
        Set m_rows(i) = New FormatRow
        m_rows(i).Build Me, CStr(titles(i)), CStr(notes(i)), ROW_TOP + i * ROW_HEIGHT, (i = 0)
    Next i

    Set m_noGaps = AddTick("No gaps between paragraphs", 12, 268, 180)
    Set m_margins = AddTick("Standard margins in every table", 200, 268, 200)

    Set c = AddFormControl(Me, "CommandButton", 12, 296, 72, 24)
    c.Caption = "Cancel"
    c.Cancel = True                 ' the Esc key
    Set m_cancel = c
    Set c = AddFormControl(Me, "CommandButton", 278, 296, 84, 24)
    c.Caption = "Apply once"
    c.ControlTipText = "Change this document only. Your saved format stays the same."
    Set m_once = c
    Set c = AddFormControl(Me, "CommandButton", 370, 296, 98, 24)
    c.Caption = "Save and apply"
    c.ControlTipText = "The Apply Format button uses this from now on"
    c.Default = True                ' the Enter key
    Set m_save = c
    m_filling = False
End Sub

Private Function AddTick(title As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As Object
    Set AddTick = AddFormControl(Me, "CheckBox", x, y, w, 18)
    AddTick.Caption = title
    AddTick.Value = False
End Function

' ----- The columns: an unticked one shows Keep -----

Private Sub m_useSize_Click()
    ShowColumns
End Sub

Private Sub m_useFont_Click()
    ShowColumns
End Sub

Private Sub m_useGap_Click()
    ShowColumns
End Sub

Private Sub ShowColumns()
    Dim i As Long
    If m_filling Then Exit Sub
    m_filling = True
    For i = 0 To LAST_ROW
        m_rows(i).Display m_useSize.Value, m_useFont.Value, m_useGap.Value
    Next i
    m_allFonts.Enabled = m_useFont.Value
    m_filling = False
    ShowAllFonts
End Sub

' ----- The font of the whole document -----

Private Sub m_allFonts_Change()
    Dim i As Long
    If m_filling Then Exit Sub
    If m_allFonts.Text <> MIXED Then
        m_filling = True
        For i = 0 To LAST_ROW
            m_rows(i).SelectFont m_allFonts.ListIndex
        Next i
        m_filling = False
    End If
    ShowAllFonts
End Sub

' Called by a row when its font changes
Public Sub ShowAllFonts()
    Dim i As Long, pick As Long
    If m_filling Then Exit Sub
    pick = m_rows(0).FontIndex
    For i = 1 To LAST_ROW
        If m_rows(i).FontIndex <> pick Then pick = m_allFonts.ListCount - 1     ' Mixed
    Next i
    m_filling = True
    m_allFonts.ListIndex = pick
    m_filling = False
End Sub

' ----- Closing -----

Private Sub m_cancel_Click()
    Me.Hide
End Sub

Private Sub m_once_Click()
    m_confirmed = True
    Me.Hide
End Sub

Private Sub m_save_Click()
    m_confirmed = True
    m_toSave = True
    Me.Hide
End Sub

' The X in the corner is Cancel. The form is only hidden: DocCustomise still reads it.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Dim i As Long
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    Else
        For i = 0 To LAST_ROW
            Set m_rows(i) = Nothing         ' each row also points to this form
        Next i
    End If
End Sub
