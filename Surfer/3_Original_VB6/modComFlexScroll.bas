Attribute VB_Name = "modComFlexScroll"
 Option Explicit

 
 Private Declare Function CallWindowProc Lib "user32.dll" Alias "CallWindowProcA" ( _
    ByVal lpPrevWndFunc As Long, _
    ByVal hWnd As Long, _
    ByVal Msg As Long, _
    ByVal wParam As Long, _
    ByVal lparam As Long) As Long


    Private Declare Function SetWindowLong Lib "user32.dll" Alias "SetWindowLongA" ( _
    ByVal hWnd As Long, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long


    Public Const MK_CONTROL = &H8
    Public Const MK_LBUTTON = &H1
    Public Const MK_RBUTTON = &H2
    Public Const MK_MBUTTON = &H10
    Public Const MK_SHIFT = &H4
    Private Const GWL_WNDPROC = -4
    Private Const WM_MOUSEWHEEL = &H20A


    Dim LocalHwnd As Long
    Dim LocalPrevWndProc As Long
    Dim MyForm As Form


Private Function WindowProc(ByVal Lwnd As Long, ByVal Lmsg As Long, ByVal wParam As Long, ByVal lparam As Long) As Long
10    On Error GoTo ErrorHandler


          Dim MouseKeys As Long
          Dim Rotation As Long
          Dim Xpos As Long
          Dim Ypos As Long

20        If Lmsg = WM_MOUSEWHEEL Then
30            MouseKeys = wParam And 65535
40            Rotation = wParam / 65536
50            Xpos = lparam And 65535
60            Ypos = lparam / 65536
70            MyForm.MouseWheel MouseKeys, Rotation, Xpos, Ypos
80        End If
90        WindowProc = CallWindowProc(LocalPrevWndProc, Lwnd, Lmsg, wParam, lparam)

Exiting:
100       Exit Function
ErrorHandler:
110       Call ErrorLogWrite("ERR", "Player WindowProc: " & Err.Description)
120       Resume Exiting
End Function

Public Sub WheelHook(PassedForm As Form)
On Error GoTo ErrorHandler

    Set MyForm = PassedForm
    LocalHwnd = PassedForm.hWnd
    LocalPrevWndProc = SetWindowLong(LocalHwnd, GWL_WNDPROC, AddressOf WindowProc)

Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player WheelHook: " & Err.Number)
    Resume Exiting
End Sub

Public Sub WheelUnHook()
On Error GoTo ErrorHandler
    
    Dim WorkFlag As Long

    On Error Resume Next
    WorkFlag = SetWindowLong(LocalHwnd, GWL_WNDPROC, LocalPrevWndProc)
    Set MyForm = Nothing

Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player WheelUnHook: " & Err.Number)
    Resume Exiting
End Sub
