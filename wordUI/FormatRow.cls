Attribute VB_Name = "FormatRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' =============================================================================
' CLASS: FormatRow
' Purpose: One row of CustomiseForm: the choices for one part of the document.
'          The first choice of every list is Keep, which leaves that setting alone.
' =============================================================================

Private Const SIZE_MIN As Long = -5
Private Const SIZE_MAX As Long = 10

Private WithEvents m_less As MSForms.CommandButton
Private WithEvents m_more As MSForms.CommandButton
Private m_size As Object
Private m_font As Object
Private m_gap As Object
Private m_blue As Object
Private m_delta As Long
Private m_available As Boolean

Public Sub Build(frm As Object, title As String, note As String, ByVal y As Single, ByVal available As Boolean)
    Dim c As Object
    Dim item As Variant

    m_available = available

    Set c = AddFormControl(frm, "Label", 12, y, 112, 13)
    c.Caption = title
    c.Font.Bold = True
    c.Enabled = available
    Set c = AddFormControl(frm, "Label", 12, y + 13, 112, 13)
    c.Caption = IIf(available, note, "None in this document")
    c.ForeColor = RGB(96, 96, 96)

    Set c = AddFormControl(frm, "CommandButton", 128, y + 2, 22, 20)
    c.Caption = "-"
    c.ControlTipText = title & ": 1 pt smaller"
    c.Enabled = available
    Set m_less = c
    Set m_size = AddFormControl(frm, "Label", 150, y + 6, 44, 13)
    m_size.TextAlign = 2            ' centred
    m_size.Enabled = available
    Set c = AddFormControl(frm, "CommandButton", 194, y + 2, 22, 20)
    c.Caption = "+"
    c.ControlTipText = title & ": 1 pt bigger"
    c.Enabled = available
    Set m_more = c

    Set m_font = AddFormControl(frm, "ComboBox", 228, y + 3, 120, 18)
    For Each item In Array("Keep", "Arial", "EYInterstate Light", "Times New Roman", "Calibri")
        m_font.AddItem item
    Next item
    Set m_gap = AddFormControl(frm, "ComboBox", 358, y + 3, 76, 18)
    For Each item In Array("Keep", "Single", "1.15 lines", "1.5 lines")
        m_gap.AddItem item
    Next item
    For Each item In Array(m_font, m_gap)
        item.Style = 2              ' a choice from the list only
        item.Enabled = available
    Next item

    Set m_blue = AddFormControl(frm, "CheckBox", 466, y + 3, 18, 18)
    m_blue.Caption = ""
    m_blue.ControlTipText = title & ": blue text to black"
    m_blue.Enabled = available

    KeepAll
End Sub

Public Sub KeepAll()
    SetDelta 0
    m_font.ListIndex = 0
    m_gap.ListIndex = 0
    m_blue.Value = False
End Sub

' The choices of last time, kept as "font|spacing|blue". The size always starts at Keep, or
' the text would grow again with every Apply.
Public Property Get Saved() As String
    Saved = m_font.ListIndex & "|" & m_gap.ListIndex & "|" & IIf(m_blue.Value, 1, 0)
End Property

Public Property Let Saved(ByVal choices As String)
    Dim v As Variant
    v = Split(choices, "|")
    If UBound(v) <> 2 Then Exit Property
    If Val(v(0)) > 0 And Val(v(0)) < m_font.ListCount Then m_font.ListIndex = Val(v(0))
    If Val(v(1)) > 0 And Val(v(1)) < m_gap.ListCount Then m_gap.ListIndex = Val(v(1))
    m_blue.Value = (Val(v(2)) = 1)
End Property

' True when there is something to change in this part
Public Property Get HasChoice() As Boolean
    HasChoice = m_available And (m_delta <> 0 Or m_font.ListIndex > 0 Or m_gap.ListIndex > 0 Or m_blue.Value)
End Property

' Points to add to every size, 0 to keep it
Public Property Get SizeDelta() As Long
    SizeDelta = m_delta
End Property

' "" to keep the font
Public Property Get FontName() As String
    If m_font.ListIndex > 0 Then FontName = m_font.List(m_font.ListIndex)
End Property

' 0 to keep, 1 single, 2 for 1.15 lines, 3 for 1.5 lines
Public Property Get Spacing() As Long
    Spacing = m_gap.ListIndex
End Property

Public Property Get BlueToBlack() As Boolean
    BlueToBlack = m_blue.Value
End Property

Private Sub m_less_Click()
    SetDelta m_delta - 1
End Sub

Private Sub m_more_Click()
    SetDelta m_delta + 1
End Sub

Private Sub SetDelta(ByVal points As Long)
    If points < SIZE_MIN Or points > SIZE_MAX Then Exit Sub
    m_delta = points
    If points = 0 Then
        m_size.Caption = "Keep"
    Else
        m_size.Caption = Format$(points, "+0;-0") & " pt"
    End If
End Sub
