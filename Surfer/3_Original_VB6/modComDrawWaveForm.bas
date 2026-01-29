Attribute VB_Name = "modComDrawWaveForm"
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
50        drawHandle = BASS_StreamCreateFile(BASSFALSE, FileName, 0, 0, BASS_STREAM_DECODE)

60        msLength = BASS_ChannelGetLength(drawHandle, BASS_POS_BYTE)
        
          'Debug.Print msLength

          
          ' larger than 15 mins
70        If msLength > 158768640 Then
80            Call BASS_StreamFree(drawHandle)
90            Exit Sub
100       ElseIf msLength <= 0 Then
110           Call BASS_StreamFree(drawHandle)
120           Call ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: none file " & FileName)
130           Exit Sub
140       End If
            
150       DoEvents

160       sBpp = msLength \ WF_WIDTH_

170       pgbar.value = 0
180       pgbar.max = WF_WIDTH_
190       pgbar.min = 0
200       pgbar.Visible = True
            
         
210       Do While (pos > -1)
          
220           Level = BASS_ChannelGetLevel(drawHandle)  ' scan peaks
230           pos = (BASS_ChannelGetPosition(drawHandle) / sBpp)
240           ReDim Preserve wrBuf(pos)
              
250           If (peak(0) < LoWord(Level)) Then peak(0) = LoWord(Level) ' set left peak
              'If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak
              
260           If (BASS_ChannelIsActive(drawHandle) = 0) Then
270               pos = -1 ' reached the end
280           Else
290               pos = (BASS_ChannelGetPosition(drawHandle) / sBpp)
300           End If
310           If (pos > cpos) Then
320               wrBuf(pos) = peak(0)
330               If pos < pgbar.max Then pgbar.value = pos
340               If (pos >= WF_WIDTH_) Then Exit Do ' gone off end of display
350               cpos = pos
360               peak(0) = 0
                  'peak(1) = 0
370           End If
              
380           DoEvents
390       Loop

          
400       pgbar.Visible = False
         
410       iFile = FreeFile
          
420       If sFileExist(peakFile) = True Then
430           Call removeFileAttr(peakFile)
440           Kill (peakFile)
450       End If

460       Open peakFile For Binary As #iFile

470       Put #iFile, , wrBuf

480       Close #iFile
          
490       Call BASS_StreamFree(drawHandle) ' free the decoder
         

500   Exit Sub
ErrorHandler:
510       Close #iFile
520       Call ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: " & Err.Description & "  " & Erl & "  " & extension & " " & FileName)
530       pgbar.Visible = False
540       Call BASS_StreamFree(drawHandle)
End Sub

