Attribute VB_Name = "modComMMSCustomDSP"
Option Explicit


Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal bufferSamplesLength As Long)

' define the data structure containing the parameters that will be passed to the external Balance DSP
' it's important that this data structure reflects exactly (also in terms of bytes length) the data structure
' used inside the DLL contaning the external Balance DSP
Type BALANCE_PARAMETERS
    nBalancePercentage As Integer
End Type

' define the data structure containing the parameters that will be passed to the external DSP
' it's important that this data structure reflects exactly (also in terms of bytes length) the data structure
' used inside the DLL contaning the external DSP
Type BASSBOOST_PARAMETERS
    nSampleRate As Long
    nFrequencyHz As Integer
    nBoostdB As Integer
End Type

' define the data structure for obtaining info about the DSP's user interface
' it's important that this data structure reflects exactly (also in terms of bytes length) the data structure
' used inside the DLL contaning the external DSP
Type DSP_EDITOR_WINDOW_INFO
    hWnd As OLE_HANDLE
    bIsVisible As Byte
    nLeftPosPx As Long
    nTopPosPx As Long
    nWidthPx As Long
    nHeightPx As Long
End Type

' Reverb internal DSP variables
Public Const BUFFERLEN = 1200               ' length of the reverb's buffer
Public buffReverb(BUFFERLEN, 2) As Single   ' buffer
Public posReverb As Long                    ' current position in buffer

' Balance internal DSP variables
Public g_nBalancePercentageInternal As Integer

' Reverb internal DSP
Public Sub ReverbCallback(ByVal bufferSamples As Long, ByVal bufferSamplesLength As Long, ByVal nUserData As Long)
    Dim buffTemp() As Single
    ReDim buffTemp(bufferSamplesLength / 4) As Single

    Call CopyMemory(buffTemp(0), ByVal bufferSamples, bufferSamplesLength)

    Dim index As Long
    For index = 0 To (bufferSamplesLength / 4) - 1 Step 2
        Dim left As Single, right As Single
        left = buffTemp(index) + (buffReverb(posReverb, 1) / 2)
        right = buffTemp(index + 1) + (buffReverb(posReverb, 0) / 2)
        
        buffReverb(posReverb, 0) = left
        buffTemp(index) = left
        buffReverb(posReverb, 1) = right
        buffTemp(index + 1) = right
        
        posReverb = posReverb + 1
        If (posReverb = BUFFERLEN) Then
            posReverb = 0
        End If
    Next index

    Call CopyMemory(ByVal bufferSamples, buffTemp(0), bufferSamplesLength)
End Sub

' Balance internal DSP
Public Sub BalanceCallback(ByVal bufferSamples As Long, ByVal bufferSamplesLength As Long, ByVal nUserData As Long)
    If g_nBalancePercentageInternal = 0 Then
        Exit Sub
    End If

    Dim buffTemp() As Single
    ReDim buffTemp(bufferSamplesLength / 4) As Single

    Call CopyMemory(buffTemp(0), ByVal bufferSamples, bufferSamplesLength)

    Dim length As Long
    Dim index As Long
    length = bufferSamplesLength
    index = 0
    Do While length > 0
        If g_nBalancePercentageInternal < 0 Then
            buffTemp(index + 1) = buffTemp(index + 1) * (100 + g_nBalancePercentageInternal) / 100
        Else
            buffTemp(index) = buffTemp(index) * (100 - g_nBalancePercentageInternal) / 100
        End If
        
        length = length - 8
        index = index + 2
    Loop

    Call CopyMemory(ByVal bufferSamples, buffTemp(0), bufferSamplesLength)
End Sub


