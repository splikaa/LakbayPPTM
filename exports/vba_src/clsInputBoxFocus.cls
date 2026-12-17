VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsInputBoxFocus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents BoxBg As MSForms.Label
Public WithEvents DateValLbl As MSForms.Label
Public TargetTextBox As MSForms.TextBox
Public TargetComboBox As MSForms.ComboBox
Public ParentForm As Object
Public DateSlotIndex As Long

Private Sub HandleFocusClick()
    If DateSlotIndex > 0 And Not ParentForm Is Nothing Then
        ParentForm.OpenDatePickerForSlot DateSlotIndex
    ElseIf Not TargetTextBox Is Nothing Then
        If TargetTextBox.Visible And TargetTextBox.Enabled Then
            On Error Resume Next
            TargetTextBox.SetFocus
            On Error GoTo 0
        End If
    ElseIf Not TargetComboBox Is Nothing Then
        If TargetComboBox.Visible And TargetComboBox.Enabled Then
            On Error Resume Next
            TargetComboBox.SetFocus
            On Error GoTo 0
        End If
    End If
End Sub

Private Sub BoxBg_Click()
    HandleFocusClick
End Sub

Private Sub DateValLbl_Click()
    HandleFocusClick
End Sub
