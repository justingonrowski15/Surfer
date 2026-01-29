Attribute VB_Name = "modComDrawWaveForm24"
Option Explicit

Public WF_WIDTH_ As Long


' scan the peaks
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

             
       '   Call BASS_SetDevice(defSndCrdPFL)
50        drawHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_DECODE)

60        msLength = BASS_ChannelGetLength(drawHandle, BASS_POS_BYTE)
        
          
      '          ' larger than 15 mins
      '100       If msLength > 158768640 Then
      '110           Call BASS_StreamFree(drawHandle)
      '120           Exit Sub
      '          Else
          
70        If msLength <= 0 Then
80            Call BASS_StreamFree(drawHandle)
90            Call ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: none file " & FileName)
100           Exit Sub
110       End If
            
120       DoEvents

130       sBpp = msLength \ WF_WIDTH_

140       pgbar.value = 0
150       pgbar.max = WF_WIDTH_
160       pgbar.min = 0
170       pgbar.Visible = True
            
         
180       Do While (pos > -1)
          
190           Level = BASS_ChannelGetLevel(drawHandle)  ' scan peaks
200           pos = (BASS_ChannelGetPosition(drawHandle, BASS_POS_BYTE) / sBpp)
210           ReDim Preserve wrBuf(pos)
              
220           If (peak(0) < LoWord(Level)) Then peak(0) = LoWord(Level) ' set left peak
              'If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak
              
230           If (BASS_ChannelIsActive(drawHandle) = 0) Then
240               pos = -1 ' reached the end
250           Else
260               pos = (BASS_ChannelGetPosition(drawHandle, BASS_POS_BYTE) / sBpp)
270           End If
280           If (pos > cpos) Then
290               wrBuf(pos) = peak(0)
300               If pos < pgbar.max Then pgbar.value = pos
310               If (pos >= WF_WIDTH_) Then Exit Do ' gone off end of display
320               cpos = pos
330               peak(0) = 0
                  'peak(1) = 0
340           End If
              
350           DoEvents
360       Loop

          
370       pgbar.Visible = False
         
380       iFile = FreeFile
          
390       If sFileExist2(peakFile) = True Then
400           Call removeFileAttr(peakFile)
410           Kill (peakFile)
420       End If

430       Open peakFile For Binary As #iFile

440       Put #iFile, , wrBuf

450       Close #iFile
          
460       Call BASS_StreamFree(drawHandle) ' free the decoder
         

470   Exit Sub
ErrorHandler:
480       Close #iFile
          
490       Call ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: " & Err.Description & "  " & Erl & "  " & extension & " " & FileName)
500       pgbar.Visible = False
510       Call BASS_StreamFree(drawHandle)
End Sub

