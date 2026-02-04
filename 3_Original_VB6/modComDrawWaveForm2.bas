Attribute VB_Name = "modComDrawWaveForm2"
Option Explicit

Public WF_WIDTH_ As Long

Public Sub CreateWaveFormPeakFile(FileName As String, pgbar As ccrpProgressBar)
10    On Error GoTo ErrorHandler
          
          Dim cpos As Long
          Dim peak(2) As Long
          Dim Level As Long
          Dim pos As Long
          Dim wrBuf() As Long
          Dim msLength As Long
          Dim drawHandle As Long
          Dim iFile As String
          Dim extension As String
          Dim peakFile As String
          Dim sBpp As Long
          
20        DoEvents
30        extension = Right$(FileName, 4)
            
40        peakFile = Replace$(FileName, extension, ".42p")
             
50        drawHandle = BASS_StreamCreateFile(BASSFALSE, FileName, 0, 0, BASS_STREAM_DECODE)
          msLength = BASS_ChannelGetLength(drawHandle)
          
          ' larger than 15 mins
60        If msLength > 158768640 Then
70              Call BASS_StreamFree(drawHandle)
80              Exit Sub
90        End If
            
100       DoEvents
            
110       sBpp = msLength \ WF_WIDTH_

120       pgbar.value = 0
130       pgbar.max = WF_WIDTH_
140       pgbar.min = 0
150       pgbar.Visible = True

         
160       Do While (pos > -1)
          
170           Level = BASS_ChannelGetLevel(drawHandle)  ' scan peaks
180           pos = (BASS_ChannelGetPosition(drawHandle) / sBpp)
              
190           ReDim Preserve wrBuf(pos)
              
200           If (peak(0) < LoWord(Level)) Then peak(0) = LoWord(Level) ' set left peak
              'If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak
              
210           If (BASS_ChannelIsActive(drawHandle) = 0) Then
220               pos = -1 ' reached the end
230           Else
240               pos = (BASS_ChannelGetPosition(drawHandle) / sBpp)
250           End If
260           If (pos > cpos) Then
270               wrBuf(pos) = peak(0)
280               If pos < pgbar.max Then pgbar.value = pos
290               If (pos >= WF_WIDTH_) Then Exit Do ' gone off end of display
300               cpos = pos
310               peak(0) = 0
                  'peak(1) = 0
320           End If
              
330           DoEvents
340       Loop
          
350       pgbar.Visible = False
         
360       iFile = FreeFile
          
370       If sFileExist(peakFile) = True Then
380           Call removeFileAttr(peakFile)
390           Kill (peakFile)
400       End If

410       Open peakFile For Binary As iFile

420       Put iFile, , wrBuf

430       Close iFile
          
440       Call BASS_StreamFree(drawHandle) ' free the decoder
          
450   Exit Sub
ErrorHandler:
460       Call ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: " & Err.Description & "  " & Erl & "  " & extension & " " & FileName)
470       pgbar.Visible = False
480       Call BASS_StreamFree(drawHandle)
End Sub

