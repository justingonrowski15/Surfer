Attribute VB_Name = "modComBassSynth"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' modSynth.bas - Copyright (c) 2006-2007 (: JOBnik! :) [Arthur Aminov, ISRAEL]
'                                                      [http://www.jobnik.org]
'                                                      [  jobnik@jobnik.org  ]
'
' Other source: frmSynth.frm
'
' BASS Simple Synth
' Originally translated from - synth.c - Example of Ian Luck
'//////////////////////////////////////////////////////////////////////////////


Private Const PI = 3.14159265358979
Private Const TABLESIZE = 2048
Private sinetable(TABLESIZE) As Long     ' sine table
Private Const KEYS_ = 20
Private keys As Variant
Private Const MAXVOL = 4000    ' higher value = longer fadeout

Private vol(KEYS_) As Long, pos(KEYS_) As Long   ' keys' volume & pos

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal length As Long)


Private synthHandle As Long
Private fx(9) As Long ' effect handles
Private R As Long, buflen As Long
Private fxname As Variant

Public Sub playSynth()
On Error GoTo ErrorHandler
    
    Call BASS_StreamFree(synthHandle)
    
    ' create a stream, stereo so that effects sound nice
    synthHandle = BASS_StreamCreate(44100, 2, 0, AddressOf WriteStream, 0)
    
    If (BASS_ChannelPlay(synthHandle, BASSFALSE) = 0) Then
    
    Else
        
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "playSynth: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

' stream writer
Public Function WriteStream(ByVal handle As Long, ByVal buffer As Long, ByVal length As Long, ByVal user As Long) As Long
On Error GoTo ErrorHandler
    
    Dim n As Long, S As Long, c As Long
    Dim f As Single
    Dim Buf() As Integer
    ReDim Buf(length) As Integer

    For n = 0 To KEYS_ - 1
        If (vol(n)) Then
            f = (2 ^ ((n + 3) / 12#)) * TABLESIZE * 440# / 44100#
            c = 0
            Do While (c < length / 4 And vol(n))
                S = sinetable((pos(n) * f) And (TABLESIZE - 1)) * vol(n) / MAXVOL
                pos(n) = pos(n) + 1
                S = S + Buf(c * 2)
                ' clip
                If (S > 32767) Then S = 32767
                If (S < -32768) Then S = -32768
                ' left and right channels are the same
                Buf(c * 2) = S
                Buf(c * 2 + 1) = S
                If (vol(n) < MAXVOL) Then vol(n) = vol(n) - 1
                c = c + 1
            Loop
        End If
    Next n

    Call CopyMemory(ByVal buffer, Buf(0), length)

    WriteStream = length

ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "WriteStream: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

