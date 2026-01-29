Attribute VB_Name = "modComDB_MetaData_MMS_System"
Option Explicit

Public Type POINTAPI
    X As Long
    Y As Long
End Type

Public Type rectangle
    Left As Long
    top As Long
    Right As Long
    Bottom As Long
End Type

Public Declare Function BitBlt Lib "gdi32" (ByVal hDC_Destination As Long, _
        ByVal X_Dest As Long, ByVal Y_Dest As Long, ByVal Width_Dest As Long, _
        ByVal Height_Dest As Long, ByVal hDC_Source As Long, ByVal X_Src As Long, _
        ByVal Y_Src As Long, ByVal RasterOperation As Long) As Long
Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Public Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hGDIObj As Long) As Long
Public Declare Function DeleteObject Lib "gdi32" (ByVal hGDIObj As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Public Declare Function MoveToEx Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long, lpPoint As POINTAPI) As Long
Public Declare Function LineTo Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long) As Long
Public Declare Function CreatePen Lib "gdi32" (ByVal nPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long
Public Declare Function InvalidateRect Lib "user32" (ByVal hwnd As Long, lpRect As rectangle, ByVal bErase As Long) As Long


