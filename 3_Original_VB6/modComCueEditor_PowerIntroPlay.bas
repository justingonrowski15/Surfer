Attribute VB_Name = "modComCueEditor_PowerIntroPlay"
Option Explicit

Public powerIntroHandle As Long


Public Sub playPowerIntro(ID As Long, startCue As Double)
On Error GoTo ErrorHandler
    
    Dim playFile As String
    Dim volume As Integer
    
    If (BASS_ChannelIsActive(powerIntroHandle)) Then
        Call BASS_ChannelStop(powerIntroHandle)
        Call BASS_StreamFree(powerIntroHandle)
        powerIntroHandle = 0
    End If
    
    playFile = GetTotalPath("S", ID)
     
    Call BASS_SetDevice(defSndCrdPFL)
    powerIntroHandle = BASS_StreamCreateFile(False, StrPtr(playFile), 0, 0, BASS_STREAM_AUTOFREE)
    Call BASS_ChannelUpdate(powerIntroHandle, 2000)
    Call BASS_ChannelSetAttribute(powerIntroHandle, BASS_ATTRIB_VOL, SetVolume(volume) / 100)
    
    If startCue > 0 Then Call BASS_ChannelSetPosition(powerIntroHandle, BASS_ChannelSeconds2Bytes(powerIntroHandle, startCue), BASS_POS_BYTE)
    
    If (BASS_ChannelPlay(powerIntroHandle, BASSFALSE) = 0) Then
        Call MsgBox("A hanganyagot nem sikerül lejátszani, mert nem található!" & vbNewLine & playFile, vbCritical, defApplicationName) 'sysCaptions_editor_warning(28)
    Else
        frm42NetCueEditor.powerIntroOn = True
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPowerIntro: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub offPowerIntro()
On Error GoTo ErrorHandler

    If (BASS_ChannelIsActive(powerIntroHandle)) Then
        Call BASS_ChannelStop(powerIntroHandle)
        Call BASS_StreamFree(powerIntroHandle)
        powerIntroHandle = 0
    End If
    
    frm42NetCueEditor.powerIntroOn = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "offPowerIntro: " & Err.Number & "  " & Err.Description)
End Sub
