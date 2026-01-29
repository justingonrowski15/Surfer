Attribute VB_Name = "modComBassSettings"
Option Explicit

Public bassShowSettings As Integer

' Returns - DirectX version
Public Function GetDXver() As Byte
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetDXver = bi.dsver
End Function

Public Function GetDriver() As String
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetDriver = bi.driver
End Function

Public Function GetEax() As Boolean
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetEax = bi.eax
End Function

Public Function GetFlags() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetFlags = bi.flags
End Function

Public Function GetFreq() As Byte
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetFreq = bi.freq
End Function

Public Function GetHwSize() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetHwSize = bi.hwsize
End Function

Public Function GetHwfree() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetHwfree = bi.hwfree
End Function

Public Function GetMinRate() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetMinRate = bi.minrate
End Function

Public Function GetMaxRate() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetMaxRate = bi.minrate
End Function

Public Function GetMinBuffer() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetMinBuffer = bi.minbuf
End Function


Public Function GetLatency() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetLatency = bi.latency
End Function

Public Function GetFreeSamples() As Long
    Dim bi As BASS_INFO
    Call BASS_GetInfo(bi)
    GetFreeSamples = bi.freesam
End Function

