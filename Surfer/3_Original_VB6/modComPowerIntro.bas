Attribute VB_Name = "modComPowerIntro"
Option Explicit

Dim PFLPowerIntro_ReadBuf() As Long

Sub readPeekFilePowerIntro()
10    On Error GoTo ErrorHandler

          Dim peakFile As String
          Dim iFile As Integer
          Dim i As Integer
          
20        peakFile = GetTotalPath("S", LOOP_PowerIntroID)
30        peakFile = Replace(peakFile, Right$(peakFile, 4), ".42p")

'Debug.Print peakFile
          
40        ReDim Preserve PFLPowerIntro_ReadBuf(WF_WIDTH_)
          
50        iFile = FreeFile

60        Open peakFile For Binary As iFile

70        Get iFile, , PFLPowerIntro_ReadBuf

80        Close iFile

90    Exit Sub
ErrorHandler:
100       Call ErrorLogWrite("ERR", "readPeekFilePowerIntro: " & Err.Description & " " & Erl)
End Sub

Sub WaveFormDrawPowerIntro()
10    On Error GoTo ErrorHandler
          
          Dim lLine As Integer
          Dim HEIGHT_SIGNAL As Integer
          Dim multipleCoeffs As Double  ' added 20091111, and HEIGHT_SIGNAL / 40000
          Dim lLine_SignalWidth As Integer ' added 20091111 represents lLine * wDividerSignal(track - 3) * Screen.TwipsPerPixelX
          Dim wDividerSignal As Double
          
          Dim tmpBuf() As Long, t As Integer
20        ReDim Preserve tmpBuf(WF_WIDTH_)
          
30        For t = 0 To WF_WIDTH_ - 1
40            tmpBuf(t) = PFLPowerIntro_ReadBuf(t)
50        Next t
          
60        'Debug.Print WF_WIDTH_

70        With frmCueEditor2.fraPowerIntro
80            HEIGHT_SIGNAL = .height * 0.5
90            .AutoRedraw = True
100           .Cls
              
110           .backColor = &H0&
                
120            wDividerSignal = .width / (WF_WIDTH_ * Screen.TwipsPerPixelX)
121           'wDividerSignal = .width / WF_WIDTH_ * Screen.TwipsPerPixelX)
                
130           .foreColor = &HFFFF&
            
              'Debug.Print "wDividerSignal: " & wDividerSignal
              
140           .DrawWidth = 1
150           multipleCoeffs = HEIGHT_SIGNAL / 40000
              
160           If (Not tmpBuf) = True Then Exit Sub
170           For lLine = 0 To UBound(tmpBuf)
180               'Debug.Print tmpBuf(lLine)
                  lLine_SignalWidth = lLine * wDividerSignal * Screen.TwipsPerPixelX
190               'lLine_SignalWidth = lLine * wDividerSignal
200               frmCueEditor2.fraPowerIntro.Line (lLine_SignalWidth, HEIGHT_SIGNAL + (tmpBuf(lLine) * multipleCoeffs))-(lLine_SignalWidth, HEIGHT_SIGNAL - (tmpBuf(lLine) * multipleCoeffs))
210           Next lLine
220           .AutoRedraw = False
230       End With

ExitFromSub:
240       Exit Sub
ErrorHandler:
250       Call ErrorLogWrite("ERR", "WaveFormDrawPowerIntro: " & Err.Number & " " & Err.Description & " " & Erl)
260       Resume ExitFromSub
End Sub

