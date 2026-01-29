Attribute VB_Name = "modComGetInfos"
Option Explicit

Public Function GetInfosWithAttention_Universal(pflDevice As Integer, playFile As String) As String
On Error GoTo ErrorHandler
    
    Dim infoHandle As Long
    Dim thisSampleRate As Long
    Dim sampleRateAttention As String
    
    Call BASS_SetDevice(pflDevice)
    
    If BASSVERSION = &H203 Then
        infoHandle = BASS_StreamCreateFile(BASSFALSE, playFile, 0, 0, BASS_STREAM_AUTOFREE)
    ElseIf BASSVERSION = &H204 Then
        infoHandle = BASS_StreamCreateFile(False, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    End If
    
    thisSampleRate = GetFrequency(infoHandle)
    If thisSampleRate <> defEncoderSampleRate Then sampleRateAttention = "!!!"
    
    GetInfosWithAttention_Universal = sampleRateAttention & " " & thisSampleRate & "Hz " & GetBits(infoHandle) & " bit " & GetMode(infoHandle) & " " & GetType(infoHandle) & " " & GetBitrate(infoHandle)
    
    Call BASS_StreamFree(infoHandle)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetInfosWithAttention_Universal: " & Err.Number & "  " & Err.Description)
End Function

Public Function GetInfosWithAttention_Short_Universal(pflDevice As Integer, playFile As String) As String
On Error GoTo ErrorHandler
    
    Dim infoHandle As Long
    Dim thisSampleRate As Long
    Dim sampleRateAttention As String
    
    If pflDevice > -1 Then Call BASS_SetDevice(pflDevice)
    
    If BASSVERSION = &H203 Then
        infoHandle = BASS_StreamCreateFile(BASSFALSE, playFile, 0, 0, BASS_STREAM_AUTOFREE)
    ElseIf BASSVERSION = &H204 Then
        infoHandle = BASS_StreamCreateFile(False, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    End If
    
    thisSampleRate = GetFrequency(infoHandle)
    
    GetInfosWithAttention_Short_Universal = thisSampleRate & "Hz " & GetBits(infoHandle) & " bit " & GetMode(infoHandle) & " " & GetType(infoHandle) & " " & GetBitrate(infoHandle)
    
    Call BASS_StreamFree(infoHandle)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetInfosWithAttention_Short_Universal: " & Err.Number & "  " & Err.Description)
End Function


