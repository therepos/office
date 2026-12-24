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
' Purpose: One row of CustomiseForm: the size, font and line spacing of one part.
'          The first choice of every list is Keep, which leaves that setting alone.
' =============================================================================

Private Const COL_SIZE As Long = 0
Private Const COL_FONT As Long = 1
Private Const COL_GAP As Long = 2

Private WithEvents m_size As MSForms.ComboBox
Private WithEvents m_font As MSForms.ComboBox
Private WithEvents m_gap As MSForms.ComboBox
Private m_form As Object
Private m_pick(0 To 2) As Long          ' the choice in each list, also while its column is unticked
Private m_values(0 To 2) As Variant     ' what each choice is in the saved text
Private m_filling As Boolean

Public Sub Build(frm As Object, title As String, note As String, ByVal y As Single, ByVal isHeadings As Boolean)
    Dim c As Object

    Set m_form = frm
    If isHeadings Then
        m_values(COL_SIZE) = Array("", "16/13/11", "14/12/11", "18/14/12")
    Else
        m_values(COL_SIZE) = Array("", "7", "8", "9", "10", "11", "12")
    End If
    m_values(COL_FONT) = Array("", "Arial", "EYInterstate Light", "Times New Roman", "Calibri")
    m_values(COL_GAP) = Array("", "1", "1.15", "1.5")

    Set c = AddFormControl(frm, "Label", 12, IIf(Len(note) > 0, y, y + 5), 146, 13)
    c.Caption = title
    c.Font.Bold = True
    If Len(note) > 0 Then
        Set c = AddFormControl(frm, "Label", 12, y + 12, 146, 13)
        c.Caption = note
        c.ForeColor = RGB(96, 96, 96)
    End If

    m_filling = True
    Set m_size = AddList(title & ": size", 164, y, 88, COL_SIZE)
    Set m_font = AddList(title & ": font", 262, y, 118, COL_FONT)
    Set m_gap = AddList(title & ": line spacing", 390, y, 78, COL_GAP)
    m_filling = False
End Sub

Private Function AddList(tip As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal col As Long) As Object
    Dim c As Object
    Dim i As Long

    Set c = AddFormControl(m_form, "ComboBox", x, y + 2, w, 18)
    c.AddItem "Keep"
    For i = 1 To UBound(m_values(col))
        Select Case col
            Case COL_SIZE
                c.AddItem Replace(m_values(col)(i), "/", " / ") & " pt"
            Case COL_FONT
                c.AddItem m_values(col)(i)
            Case COL_GAP
                c.AddItem IIf(i = 1, "Single", m_values(col)(i) & " lines")
        End Select
    Next i
    c.Style = 2                     ' a choice from the list only
    c.ListIndex = 0
    c.ControlTipText = tip
    Set AddList = c
End Function

' "size|font|spacing"; an empty one is Keep
Public Property Get Choices() As String
    Choices = m_values(COL_SIZE)(m_pick(COL_SIZE)) & "|" & m_values(COL_FONT)(m_pick(COL_FONT)) & "|" & _
              m_values(COL_GAP)(m_pick(COL_GAP))
End Property

' Display shows them afterwards
Public Property Let Choices(ByVal saved As String)
    Dim v As Variant
    Dim col As Long, i As Long

    v = Split(saved, "|")
    For col = 0 To 2
        m_pick(col) = 0
        For i = 1 To UBound(m_values(col))
            If m_values(col)(i) = v(col) Then m_pick(col) = i
        Next i
    Next col
End Property

' A column that is not used shows Keep, and gets its choice back when it is ticked again
Public Sub Display(ByVal useSize As Boolean, ByVal useFont As Boolean, ByVal useGap As Boolean)
    m_filling = True
    ShowList m_size, useSize, m_pick(COL_SIZE)
    ShowList m_font, useFont, m_pick(COL_FONT)
    ShowList m_gap, useGap, m_pick(COL_GAP)
    m_filling = False
End Sub

Private Sub ShowList(list As Object, ByVal used As Boolean, ByVal pick As Long)
    list.ListIndex = IIf(used, pick, 0)
    list.Enabled = used
End Sub

Public Property Get FontIndex() As Long
    FontIndex = m_font.ListIndex
End Property

Public Sub SelectFont(ByVal index As Long)
    m_pick(COL_FONT) = index
    m_font.ListIndex = index
End Sub

Private Sub m_size_Change()
    If Not m_filling Then m_pick(COL_SIZE) = m_size.ListIndex
End Sub

Private Sub m_font_Change()
    If m_filling Then Exit Sub
    m_pick(COL_FONT) = m_font.ListIndex
    m_form.ShowAllFonts
End Sub

Private Sub m_gap_Change()
    If Not m_filling Then m_pick(COL_GAP) = m_gap.ListIndex
End Sub
