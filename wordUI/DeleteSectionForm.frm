VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} DeleteSectionForm
   Caption         =   "Delete section"
   ClientHeight    =   4900
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8000
   StartUpPosition =   1  'CenterOwner
   TypeInfoVer     =   1
End
Attribute VB_Name = "DeleteSectionForm"
Attribute VB_Base = "0{7C2E9B14-58D3-4F6A-B0E7-1D94A6C35F28}{E3518A7D-92C6-4D0F-8B71-64F2C09BD5E3}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' =============================================================================
' FORM: DeleteSectionForm
' Purpose: The sections of the document with a tick box each, and what to delete.
'          Used by DocDeleteSection in SubSection.
' Note:    The build makes an empty form from the lines at the top; the controls are
'          put on it here. Sizes are in points.
' =============================================================================

Private Const FORM_WIDTH As Single = 400
Private Const FORM_HEIGHT As Single = 245

Private WithEvents m_list As MSForms.ListBox
Private WithEvents m_whole As MSForms.OptionButton
Private WithEvents m_break As MSForms.OptionButton
Private WithEvents m_cancel As MSForms.CommandButton
Private WithEvents m_delete As MSForms.CommandButton
Private m_note As Object
Private m_confirmed As Boolean

' True when it was closed with Delete
Public Property Get Confirmed() As Boolean
    Confirmed = m_confirmed
End Property

' True to delete only the section break and keep the text
Public Property Get BreakOnly() As Boolean
    BreakOnly = m_break.Value
End Property

Public Property Get Picked(ByVal sec As Long) As Boolean
    Picked = m_list.Selected(sec - 1)
End Property

Public Sub AddSection(description As String, ByVal ticked As Boolean)
    m_list.AddItem description
    If ticked Then
        m_list.Selected(m_list.ListCount - 1) = True
        m_list.TopIndex = m_list.ListCount - 1
    End If
    CheckChoices
End Sub

Private Sub UserForm_Initialize()
    Dim c As Object

    Me.Width = FORM_WIDTH + Me.Width - Me.InsideWidth
    Me.Height = FORM_HEIGHT + Me.Height - Me.InsideHeight

    Set c = AddFormControl(Me, "Label", 12, 10, 376, 14)
    c.Caption = "Sections to delete"
    Set c = AddFormControl(Me, "ListBox", 12, 26, 376, 104)
    c.MultiSelect = 1               ' each click ticks or unticks
    c.ListStyle = 1                 ' with tick boxes
    Set m_list = c

    Set c = AddFormControl(Me, "Label", 12, 138, 376, 14)
    c.Caption = "What to delete"
    Set c = AddFormControl(Me, "OptionButton", 12, 152, 376, 18)
    c.Caption = "The section and everything in it"
    c.Value = True
    Set m_whole = c
    Set c = AddFormControl(Me, "OptionButton", 12, 170, 376, 18)
    c.Caption = "Only the section break"
    Set m_break = c
    Set m_note = AddFormControl(Me, "Label", 26, 188, 362, 14)
    m_note.ForeColor = RGB(96, 96, 96)

    Set c = AddFormControl(Me, "CommandButton", 236, 210, 72, 24)
    c.Caption = "Cancel"
    c.Cancel = True                 ' the Esc key
    Set m_cancel = c
    Set c = AddFormControl(Me, "CommandButton", 316, 210, 72, 24)
    c.Caption = "Delete"
    Set m_delete = c
End Sub

' Section 1 has nothing above to join, and one section has to stay
Private Sub CheckChoices()
    Dim i As Long, count As Long

    If m_delete Is Nothing Then Exit Sub        ' the form is still being made
    For i = 0 To m_list.ListCount - 1
        If m_list.Selected(i) Then count = count + 1
    Next i

    If m_list.Selected(0) Then
        If m_break.Value Then m_whole.Value = True
        m_break.Enabled = False
        m_note.Caption = "Not possible for section 1, there is nothing above it"
    Else
        m_break.Enabled = True
        m_note.Caption = "Its text stays and joins the section above, in that layout"
    End If
    m_delete.Enabled = (count > 0 And count < m_list.ListCount)
End Sub

Private Sub m_list_Change()
    CheckChoices
End Sub

Private Sub m_cancel_Click()
    Me.Hide
End Sub

Private Sub m_delete_Click()
    m_confirmed = True
    Me.Hide
End Sub

' The X in the corner is Cancel. The form is only hidden: DocDeleteSection still reads it.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    End If
End Sub
