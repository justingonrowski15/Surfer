Attribute VB_Name = "modMixerOwnSwitchOut"
Option Explicit

Public Sub AdjustOutput(Idx%, faderVol As Long)
On Error GoTo ErrorHandler

    'Dim faderVol&
    Dim PanPos&
    Dim hMem&
    Dim MCDMono As MIXERCONTROLDETAILS
    Dim MCDStereo As MIXERCONTROLDETAILS
    
    'Debug.Print Idx%

    ' If The Volume Control Is For Stereo Then...
    If MixerState(Idx).MxrChannels = 2 Then
       ' Get The Position Of The Balance.
      ' PanPos = SldrPan(Idx).value
       ' Get The Volume Of The Fader.
       'FaderVol = 65535 - frm42SwitchOut.sldVolInput.value
       'faderVol = frm42SwitchOut.sldVolInput.value
      
'       If frmMemory.Visible = True Then
'            frmMemory.lblsldVolInput.Caption = " value: " & frm42SwitchOut.sldVolInput.value & vbNewLine & _
'                                                " min: " & frm42SwitchOut.sldVolInput.min & vbNewLine & _
'                                                " max: " & frm42SwitchOut.sldVolInput.max
'       End If
        
        
        
       ' For Stereo, The Volume Is Calculated On The Setting Of The Pan Slider (Crazy).
       If PanPos >= 0 Then
          ' Pan Is To Right Of Centre So,
          ' Turn The Right Channel Up To The Volume Fader Setting,
          ' And Decrease The Left Channel Accordingly.
          MixerState(Idx).MxrRightVol = faderVol
          MixerState(Idx).MxrLeftVol = faderVol - ((PanPos / 100) * faderVol)
       Else
          ' Pan Is To Left Of Centre So,
          ' Turn The Left Channel Up To The Volume Fader Setting,
          ' And Decrease The Right Channel Accordingly.
          MixerState(Idx).MxrLeftVol = faderVol
          MixerState(Idx).MxrRightVol = faderVol + ((PanPos / 100) * faderVol)
       End If
       ' Prep The MCD Structure.
       MCDStereo.cbDetails = 4  ' Four Byte's (Size Of A Long)
       MCDStereo.cbStruct = 24
       MCDStereo.dwControlID = MixerState(Idx).MxrVolID ' Use The Vol Fader ID.
       MCDStereo.item = 0
       MCDStereo.cChannels = 2

       hMem = GlobalAlloc(&H40, 8)
       MCDStereo.paDetails = GlobalLock(hMem)
       ' Copy The Value's Of The Left And Right Channel's To The Structure.
       CopyPtrFromStruct MCDStereo.paDetails, MixerState(Idx).MxrRightVol, 8
       CopyPtrFromStruct MCDStereo.paDetails, MixerState(Idx).MxrLeftVol, 8
       ' Establish The Setting.
       mixerSetControlDetails hMixer, MCDStereo, MIXER_SETCONTROLDETAILSF_VALUE
       GlobalUnlock hMem
       GlobalFree hMem
    Else
       ' Save The New Mono Volume Setting.
       'MixerState(Idx).MxrVol = 65535 - frm42SwitchOut.sldVolInput.value
       MixerState(Idx).MxrVol = faderVol

       ' Prep The MCD Structure.
       MCDMono.cbDetails = Len(MixerState(Idx).MxrVol)
       MCDMono.cbStruct = Len(MCDMono)
       MCDMono.dwControlID = MixerState(Idx).MxrVolID
       MCDMono.item = 0
       MCDMono.cChannels = 1

       hMem = GlobalAlloc(&H40, 4)
       MCDMono.paDetails = GlobalLock(hMem)
       ' Copy The Value Of The Volume To The Structure.
       CopyPtrFromStruct MCDMono.paDetails, MixerState(Idx).MxrVol, 4
       mixerSetControlDetails hMixer, MCDMono, MIXER_SETCONTROLDETAILSF_VALUE
       ' Establish The Setting.
       GlobalUnlock hMem
       GlobalFree hMem
    End If

ExitFromSub:
    Exit Sub
ErrorHandler:
    If Err.Number = 9 Then
        Call ErrorLogWrite("ERR", "Can't adjust volume: input " & Idx & " does not exist")
    Else
        Call ErrorLogWrite("ERR", "AdjustOutput: " & Err.Number & " " & Err.Description & " idx: " & Idx & " " & Erl)
    End If
    Resume ExitFromSub
End Sub

Public Sub GetMixerInfo()

    ' Purpose: Scans The Destination's Until The Speaker's Are Found.
    '          Then, Information About All Sources Connected To The Speaker's
    '          Are Saved Into The "MixerState" Array For Use In The Main Form

    Dim Dst&, Src&    ' Destination And Source Counter's.
    Dim ControlID&    ' ID Of A Given Control.

    For Dst = 0 To Destinations
        ' Prep The MIXERLINE Structure.
        ML.cbStruct = Len(ML)
        ML.dwDestination = Dst
        ' Get Destination Line Info.
        mixerGetLineInfo hMixer, ML, MIXER_GETLINEINFOF_DESTINATION

        ' Was The Component Type The Speaker's?
        If ML.dwComponentType = MIXERLINE_COMPONENTTYPE_DST_SPEAKERS Then

           ' How Many Item's Are Connected To The Speaker's?
           ' I'm Gonna Set An Upper Limit Of 10 And Set The "MaxSources" Variable.
           If ML.cConnections > 10 Then
              ML.cConnections = 10
              MaxSources = 10
           Else
              MaxSources = ML.cConnections  ' Less Than 10.
           End If

           ' Re-Dimension The "MixerState" Array.
           ' Note: The Array Is Zero Based, Element Zero Is For The Master Voume
           '       The Remaining Elements Are For The Source's.
           ReDim MixerState(MaxSources)

           ' Save The Number Of Channels For The Master Volume.
           MixerState(0).MxrChannels = ML.cChannels
           ' Update The Name Label On The Main Form.
           'frmMixer.LblName(0).Caption = Left(ML.szName, InStr(ML.szName, vbNullChar) - 1)
 
           ' Call The "GetControlID" Function So We Can Get The Control ID
           ' Of The Master Volume.
           ControlID = GetControlID(ML.dwComponentType, MIXERCONTROL_CONTROLTYPE_VOLUME)
           If ControlID <> 0 Then
              ' Prep The MCD Structure For The Master Volume Fader.
              With MCD
                  .cbDetails = 4  ' Size Of A Long In Byte's.
                  .cbStruct = 24
                  .cChannels = ML.cChannels
                  .dwControlID = ControlID
                  .item = 0
                  .paDetails = VarPtr(MixerState(0).MxrVol)
              End With
              ' Get The Master Volume Setting.
              mixerGetControlDetails hMixer, MCD, MIXER_GETCONTROLDETAILSF_VALUE
              ' Track Bar Logic Is The Reverse Of Fader's On A Hardware Mixer
              ' So Reverse The Value.
              MixerState(0).MxrVol = 65535 - MixerState(0).MxrVol
              ' Save The Master Volume Control ID.
              MixerState(0).MxrVolID = MCD.dwControlID
           Else
              ' Couldn't Get It, Disable The Fader.
              'frmMixer.SldrVol(0).Enabled = 0
           End If

           ' Call The "GetControlID" Function So We Can Get The Control ID
           ' Of The Master Mute.
           ControlID = GetControlID(ML.dwComponentType, MIXERCONTROL_CONTROLTYPE_MUTE)
           If ControlID <> 0 Then
              ' Prep The MCD Structure For The Master Mute.
              With MCD
                  .cbDetails = 4  ' Size Of A Long In Byte's.
                  .cbStruct = Len(MCD)
                  .cChannels = ML.cChannels
                  .dwControlID = ControlID
                  .item = 0
                  .paDetails = VarPtr(MixerState(0).MxrMute)
              End With
              ' Get The Master Mute Setting.
              mixerGetControlDetails hMixer, MCD, MIXER_GETCONTROLDETAILSF_VALUE
              ' Save The Master Mute Control ID.
              MixerState(0).MxrMuteID = MCD.dwControlID
           Else
              ' Couldn't Get It, Disable The Master Mute.
              'frmMixer.ChkMute(0).Enabled = 0
           End If

           ' Does This Control Have A Peak Meter With It?
           ControlID = GetControlID(ML.dwComponentType, MIXERCONTROL_CONTROLTYPE_PEAKMETER)
           If ControlID <> 0 Then
              ' It Does, Save It's ID.
              MixerState(0).MxrPeakID = ControlID
           End If

           ' Now That We've Found The Speakers And The Master Volume,
           ' Let's Get The Source's...

           For Src = 0 To ML.cConnections - 1
               ' Prep The "MIXERLINE" Struct For Source's.
               ML.cbStruct = Len(ML)
               ML.dwDestination = Dst
               ML.dwSource = Src
               ' Get The Line Info For The Current Source.
               mixerGetLineInfo hMixer, ML, MIXER_GETLINEINFOF_SOURCE

               ' Save The Channels Of The Source.
               MixerState(Src + 1).MxrChannels = ML.cChannels
               ' Update The Name Label On The Main Form.
               'frmMixer.LblName(Src + 1).Caption = Left(ML.szName, InStr(ML.szName, vbNullChar) - 1)

               ' Call The "GetControlID" Function So We Can Get The Control ID
               ' Of The Current Source Volume.
               ControlID = GetControlID(ML.dwComponentType, MIXERCONTROL_CONTROLTYPE_VOLUME)
               If ControlID <> 0 Then
                  ' Prep The MCD Structure For The Current Source Volume.
                  With MCD
                      .cbDetails = 4   ' Size Of A Long In Byte's.
                      .cbStruct = Len(MCD)
                      .cChannels = ML.cChannels
                      .dwControlID = ControlID
                      .item = 0
                      .paDetails = VarPtr(MixerState(Src + 1).MxrVol)
                  End With
                  ' Get The Current Source Volume Setting.
                  mixerGetControlDetails hMixer, MCD, MIXER_GETCONTROLDETAILSF_VALUE
                  ' Save The Volume Setting.
                  If Src + 1 = defSwitchInput Then defSwitchInputCurrentVolume = MixerState(Src + 1).MxrVol
                  MixerState(Src + 1).MxrVol = 65535 - MixerState(Src + 1).MxrVol
                  ' Save The ID
                  MixerState(Src + 1).MxrVolID = MCD.dwControlID
               Else
                  ' Couldn't Get It, So Disable The Control.
                  'frmMixer.SldrVol(Src + 1).Enabled = 0
               End If

               ' Call The "GetControlID" Function So We Can Get The Control ID
               ' Of The Current Source Mute.
               ControlID = GetControlID(ML.dwComponentType, MIXERCONTROL_CONTROLTYPE_MUTE)
               If ControlID <> 0 Then
                  ' Prep The MCD Structure For The Current Source Mute.
                  With MCD
                      .cbDetails = 4   ' Size Of A Long In Byte's.
                      .cbStruct = Len(MCD)
                      .cChannels = ML.cChannels
                      .dwControlID = ControlID
                      .item = 0
                      .paDetails = VarPtr(MixerState(Src + 1).MxrMute)
                  End With
                  ' Get The Current Source Mute Setting.
                  mixerGetControlDetails hMixer, MCD, MIXER_GETCONTROLDETAILSF_VALUE
                  ' Save The Mute Control ID.
                  MixerState(Src + 1).MxrMuteID = MCD.dwControlID
               Else
                  ' Couldn't Get It, So Disable The Control.
                  'frmMixer.ChkMute(Src + 1).Enabled = 0
               End If

               ' Does This Control Have A Peak Meter With It?
               ControlID = GetControlID(ML.dwComponentType, MIXERCONTROL_CONTROLTYPE_PEAKMETER)
               If ControlID <> 0 Then
                  ' It Does, Save It's Id.
                  MixerState(Src + 1).MxrPeakID = ControlID
               End If
           Next
           ' We Found The Destination That Is The Speaker's, So Exit The Outer Loop.
           Exit For
        End If
    Next

End Sub

