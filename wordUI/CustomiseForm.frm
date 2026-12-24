VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CustomiseForm
   Caption         =   "Customise document"
   ClientHeight    =   4360
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10300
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
' Purpose: One row per part of the document (size, font, line spacing, blue to black).
'          Used by DocCustomise in SubCustomise.
' Note:    The build makes an empty form from the lines at the top; the controls are
'          put on it here. Sizes are in points.
' =============================================================================

Private Const FORM_WIDTH As Single = 515
Private Const FORM_HEIGHT As Single = 218
Private Const ROW_TOP As Single = 30
Private Const ROW_HEIGHT As Single = 34

Private WithEvents m_keep As MSForms.CommandButton
Private WithEvents m_cancel As MSForms.CommandButton
Private WithEvents m_apply As MSForms.CommandButton
Private m_rows(0 To 3) As FormatRow
Private m_confirmed As Boolean

' True when it was closed with Apply
Public Property Get Confirmed() As Boolean
    Confirmed = m_confirmed
End Property

Public Property Get Row(ByVal part As Long) As FormatRow
    Set Row = m_rows(part)
End Property

Public Sub AddRow(ByVal part As Long, title As String, note As String, ByVal available As Boolean)
    Set m_rows(part) = New FormatRow
    m_rows(part).Build Me, title, note, ROW_TOP + part * ROW_HEIGHT, available
End Sub

Private Sub UserForm_Initialize()
    Dim c As Object
    Dim heads As Variant, lefts As Variant
    Dim i As Long

    Me.Width = FORM_WIDTH + Me.Width - Me.InsideWidth
    Me.Height = FORM_HEIGHT + Me.Height - Me.InsideHeight

    heads = Array("Part", "Size", "Font", "Line spacing", "Blue to black")
    lefts = Array(12, 128, 228, 358, 444)
    For i = 0 To 4
        Set c = AddControl("Label", lefts(i), 10, 80, 14)
        c.Caption = heads(i)
        c.ForeColor = RGB(96, 96, 96)
    Next i

    Set c = AddControl("CommandButton", 12, 182, 72, 24)
    c.Caption = "Keep all"
    c.ControlTipText = "Set every choice back to Keep"
    Set m_keep = c
    Set c = AddControl("CommandButton", 351, 182, 72, 24)
    c.Caption = "Cancel"
    c.Cancel = True                 ' the Esc key
    Set m_cancel = c
    Set c = AddControl("CommandButton", 431, 182, 72, 24)
    c.Caption = "Apply"
    c.Default = True                ' the Enter key
    Set m_apply = c
End Sub

Public Function AddControl(kind As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = Me.Controls.Add("Forms." & kind & ".1")
    c.Left = x
    c.Top = y
    c.Width = w
    c.Height = h
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    Set AddControl = c
End Function

Private Sub m_keep_Click()
    Dim i As Long
    For i = 0 To 3
        m_rows(i).KeepAll
    Next i
End Sub

Private Sub m_cancel_Click()
    Me.Hide
End Sub

Private Sub m_apply_Click()
    m_confirmed = True
    Me.Hide
End Sub

' The X in the corner is Cancel. The form is only hidden: DocCustomise still reads it.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    End If
End Sub
