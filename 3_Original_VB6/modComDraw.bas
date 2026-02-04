Attribute VB_Name = "modComDraw"
Option Explicit

Private Declare Function Polygon Lib "gdi32" (ByVal hdc As Long, lpPoint As PointLocation, ByVal nCount As Long) As Long

Private Type PointLocation
X As Long
Y As Long
End Type

Private m_Points(1 To 4) As PointLocation

Private Sub showPoligon(ByRef picTarget As PictureBox, x1 As Long, y1 As Long, x2 As Long, y2 As Long, x3 As Long, y3 As Long, x4 As Long, y4 As Long)
    Dim sXRatio As Single, sYRatio As Single
    
    ' Check PictureBox scale mode and adjust ratio
    If picTarget.ScaleMode = vbTwips Then
        sXRatio = 1 / Screen.TwipsPerPixelX
        sYRatio = 1 / Screen.TwipsPerPixelY
    Else
        sXRatio = 1
        sYRatio = 1
    End If
    
    m_Points(1).X = CLng(x1 * sXRatio)
    m_Points(1).Y = CLng(y1 * sXRatio)
    m_Points(2).X = CLng(x2 * sXRatio)
    m_Points(2).Y = CLng(y2 * sXRatio)
    m_Points(3).X = CLng(x3 * sXRatio)
    m_Points(3).Y = CLng(y3 * sXRatio)
    m_Points(4).X = CLng(x4 * sXRatio)
    m_Points(4).Y = CLng(y4 * sXRatio)
    'FillStyle = vbFSSolid
    'FillColor = vbGreen
    Polygon picTarget.hdc, m_Points(1), 4
End Sub

Public Sub drawpoligon(track As Integer, ByRef picTarget As PictureBox)
    With frm42Player
        Exit Sub
        picTarget.Cls
        
        If track > 1 Then Call showPoligon(picTarget, .lineFadeIn(track).x1, 0, 0, 0, 0, 800, .lineFadeIn(track).x2, 800)
        If track < 3 Then Call showPoligon(picTarget, picTarget.width, 0, .lineFadeOut(track).x1, 0, .lineFadeOut(track).x2, 800, picTarget.width, 800)
    End With
End Sub
