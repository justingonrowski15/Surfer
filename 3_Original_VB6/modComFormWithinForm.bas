Attribute VB_Name = "modComFormWithinForm"
Option Explicit

' ****************************************
' *
' * Comments         : Display forms within a form
' *
' ****************************************
Private Declare Function SetParent Lib "user32" _
  (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Public Function FormWithinForm(Parent As Object, Child As Object)

    'This will display a form within a form,
    'but can also be used to display and kind of child
    'control within a container.  You can adjust the
    'positioning of the parent or child as needed
    
    '*************************************************************
    On Error Resume Next
    SetParent Child.hwnd, Parent.hwnd
    FormWithinForm = (Err.Number = 0 And Err.LastDllError = 0)

End Function

