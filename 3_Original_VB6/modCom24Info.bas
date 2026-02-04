Attribute VB_Name = "modCom24Info"
Option Explicit





Public Function getBassDeviceName(device As Integer) As String
On Error GoTo ErrorHandler
    
    Dim i As BASS_DEVICEINFO
    
    Call BASS_GetDeviceInfo(device, i)
    getBassDeviceName = VBStrFromAnsiPtr(i.name)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings getBassDeviceName: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Function getBassRecordDeviceName(device As Integer) As String
On Error GoTo ErrorHandler
    
    Dim i As BASS_DEVICEINFO
    
    Call BASS_RecordGetDeviceInfo(device, i)
    getBassRecordDeviceName = VBStrFromAnsiPtr(i.name)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings getBassRecordDeviceName: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Function getBassDeviceName_Asio(device As Integer) As String
On Error GoTo ErrorHandler
    
    Dim i As BASS_ASIO_DEVICEINFO
    
    Call BASS_ASIO_GetDeviceInfo(device, i)
    getBassDeviceName_Asio = VBStrFromAnsiPtr(i.name)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings getBassDeviceName_Asio: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Function getBassActiveStatus(handle As Long) As String
On Error GoTo ErrorHandler
    
    Dim status As Integer
    
    status = BASS_ChannelIsActive(handle)
    
    Select Case status
        Case BASS_ACTIVE_STOPPED
            getBassActiveStatus = "stopped"
        Case BASS_ACTIVE_PLAYING
            getBassActiveStatus = "playing"
        Case BASS_ACTIVE_PAUSED
            getBassActiveStatus = "paused"
        Case BASS_ACTIVE_STALLED
            getBassActiveStatus = "stalled"
        Case Else
            getBassActiveStatus = "-"
    End Select
       
Exit Function
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings getBassActiveStatus: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function
