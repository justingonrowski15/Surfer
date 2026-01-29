Attribute VB_Name = "modComMMS"
Option Explicit

Public Function getWaveformResolutionByLength(selDurationInMs As Long) As Integer
On Error GoTo ErrorHandler
    
    
    If selDurationInMs <= 1000 Then
        ' less than 1 second
        getWaveformResolutionByLength = WAVEFORM_RES_MAXIMUM
    ElseIf selDurationInMs > 1000 And selDurationInMs <= 10000 Then
        ' between 1 and 10 seconds
        getWaveformResolutionByLength = WAVEFORM_RES_VERY_HIGH
    ElseIf selDurationInMs > 10000 And selDurationInMs <= 300000 Then
        ' between 10 seconds and 5 minutes
        getWaveformResolutionByLength = WAVEFORM_RES_HIGH
    ElseIf selDurationInMs > 300000 And selDurationInMs <= 900000 Then
        ' between 5 minutes and 30 minutes
        getWaveformResolutionByLength = WAVEFORM_RES_MIDDLE
    Else
        ' above 30 minutes
        getWaveformResolutionByLength = WAVEFORM_RES_LOW
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getWaveformResolutionByLength: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function GetInfos_Short_MMS() As String
On Error GoTo ErrorHandler
    
    Dim infoString As String
    Dim thisMode As Integer
    
    infoString = defEncoderSampleRate & "Hz "
    infoString = infoString & "16 bit "
    
    If defEncoderMode = 0 Then
        infoString = infoString & "Stereo "
    Else
        infoString = infoString & "Mono "
    End If
    
    If defRecordEncodeMode = 1 Then
        infoString = infoString & "Windows PCM "
    Else
        infoString = infoString & "MPEG layer 3, "
        infoString = infoString & defEncoderBitrate & " Kbps"
    End If
    
    GetInfos_Short_MMS = infoString
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetInfos_Short_MMS: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function
