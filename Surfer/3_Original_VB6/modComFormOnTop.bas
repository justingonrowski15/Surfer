Attribute VB_Name = "modComFormOnTop"
Option Explicit

' on top
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Const SWP_NOACTIVATE = &H10
Private Const SWP_NOMOVE = &H2
Private Const SWP_NOSIZE = &H1
Private Const HWND_TOPMOST = -1
Private Const HWND_NOTOPMOST = -2

Public Sub OnTop(frm As Form)
On Error Resume Next
    Call SetWindowPos(frm.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOACTIVATE Or SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Public Sub NotOnTop(frm As Form)
On Error Resume Next
    Call SetWindowPos(frm.hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOACTIVATE Or SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Public Sub SetThisFormPosition(frm As Form, formTop As Integer, formLeft As Integer, formWidth As Integer, formHeight As Integer)
On Error Resume Next
    With frm
        .Left = formLeft
        .top = formTop
        .Width = formWidth '11890
        .Height = formHeight '5000
    End With
End Sub
