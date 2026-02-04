Option Strict Off
Option Explicit On
Module modComDB_MetaData_MMS_System
	
    'Public Structure POINTAPI
    '	Dim X As Integer
    '	Dim Y As Integer
    'End Structure

    'Public Structure rectangle
    '	'UPGRADE_NOTE: Left was upgraded to Left_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '	Dim Left_Renamed As Integer
    '	Dim top As Integer
    '	'UPGRADE_NOTE: Right was upgraded to Right_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '	Dim Right_Renamed As Integer
    '	Dim Bottom As Integer
    'End Structure

    'Public Declare Function BitBlt Lib "gdi32" (ByVal hDC_Destination As Integer, ByVal X_Dest As Integer, ByVal Y_Dest As Integer, ByVal Width_Dest As Integer, ByVal Height_Dest As Integer, ByVal hDC_Source As Integer, ByVal X_Src As Integer, ByVal Y_Src As Integer, ByVal RasterOperation As Integer) As Integer
    'Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Integer) As Integer
    'Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Integer) As Integer
    'Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Integer, ByVal nWidth As Integer, ByVal nHeight As Integer) As Integer
    'Public Declare Function GetDC Lib "user32" (ByVal hwnd As Integer) As Integer
    'Public Declare Function SelectObject Lib "gdi32" (ByVal hdc As Integer, ByVal hGDIObj As Integer) As Integer
    'Public Declare Function DeleteObject Lib "gdi32" (ByVal hGDIObj As Integer) As Integer
    'Public Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Integer, ByVal hdc As Integer) As Integer
    ''UPGRADE_WARNING: Structure POINTAPI may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
    'Public Declare Function MoveToEx Lib "gdi32" (ByVal hdc As Integer, ByVal X As Integer, ByVal Y As Integer, ByRef lpPoint As POINTAPI) As Integer
    'Public Declare Function LineTo Lib "gdi32" (ByVal hdc As Integer, ByVal X As Integer, ByVal Y As Integer) As Integer
    'Public Declare Function CreatePen Lib "gdi32" (ByVal nPenStyle As Integer, ByVal nWidth As Integer, ByVal crColor As Integer) As Integer
    ''UPGRADE_WARNING: Structure rectangle may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
    'Public Declare Function InvalidateRect Lib "user32" (ByVal hwnd As Integer, ByRef lpRect As rectangle, ByVal bErase As Integer) As Integer
End Module