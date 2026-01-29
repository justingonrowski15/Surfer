Attribute VB_Name = "modComTaskBar"
Option Explicit

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
 
Private Const GWL_EXSTYLE = (-20)
Private Const WS_EX_APPWINDOW = &H40000
 

 
Public Sub PlaceOnTaskBar(hwnd As Long, bFlag As Boolean)
    'hWnd  - handle of the window
    'bFlag - True  - Show    on  Task Bar
    '        False - Remove from Task Bar
 
    Dim lRetVal As Long
 
    'Get the current style bits
    lRetVal = GetWindowLong(hwnd, GWL_EXSTYLE)
 
    If bFlag Then
        'Modify the style bits to show on the task bar
        lRetVal = lRetVal Or WS_EX_APPWINDOW
      Else
        'Modify the style bits to delete from the task bar
        lRetVal = lRetVal And Not WS_EX_APPWINDOW
    End If
 
    'Set the new style bits
    lRetVal = SetWindowLong(hwnd, GWL_EXSTYLE, lRetVal)
 
End Sub
 
