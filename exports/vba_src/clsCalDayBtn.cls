VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCalDayBtn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents DayBtn As MSForms.CommandButton
Public ParentPicker As Object
Public CellDate As Date

Private Sub DayBtn_Click()
    If Not DayBtn Is Nothing And Not ParentPicker Is Nothing Then
        If DayBtn.Enabled Then
            ParentPicker.SelectCalendarDate CellDate
        End If
    End If
End Sub
