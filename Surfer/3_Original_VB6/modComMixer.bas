Attribute VB_Name = "modComMixer"
Option Explicit


Public hMixer&         ' The Handle Of The Mixer.
Public MaxSources&     ' Number Of Output Sources Available.
Public ProductName$    ' Product Name Of The Mixer (Used In The Main Form's Caption).

Public Destinations&  ' Number Of Destination's That The Mixer Support's.

' Used For Aquiring Details About Any Given Mixer Control.
' Fader, Mute, PeakMeter...
Public MCD As MIXERCONTROLDETAILS

Public ML As MIXERLINE

Type RECT
     rLeft As Long
     rTop As Long
     rRight As Long
     rBottom As Long
End Type


' #########################################################################

' This Is A Type I've Created To Slim Down
' The Coding In The Main Form

Type MIXERSETTINGS
     MxrChannels As Long    ' Indicates Whether A Line Is Mono Or Stereo.
     MxrLeftVol As Long     ' Left Volume Value (Balance).
     MxrRightVol As Long    ' Right Volume Value (Balance).
     MxrVol As Long         ' Fader Volume.
     MxrVolID As Long       ' Fader Control ID.
     MxrMute As Long        ' Mute Status.
     MxrMuteID As Long      ' Mute Control ID.
     MxrPeakID As Long      ' Peak Meter ID.
End Type

' A Dynamic Array Of The Aformentioned Type.

Public MixerState() As MIXERSETTINGS

' #########################################################################


' Addition API Subs And Function's.

Declare Function BitBlt& Lib "gdi32" (ByVal hDestDC&, ByVal x1&, ByVal y1&, ByVal nWidth&, ByVal nHeight&, ByVal hSrcDC&, ByVal xSrc&, ByVal ySrc&, ByVal dwRop&)
Declare Function DrawEdge& Lib "user32" (ByVal ahDc&, lpRect As RECT, ByVal nEdge&, ByVal nFlags&)
Declare Function SetRect& Lib "user32" (lpRect As RECT, ByVal x1&, ByVal y1&, ByVal x2&, ByVal y2&)

Declare Sub CopyStructFromPtr Lib "kernel32" Alias "RtlMoveMemory" (struct As Any, ByVal ptr&, ByVal cb&)
Declare Sub CopyPtrFromStruct Lib "kernel32" Alias "RtlMoveMemory" (ByVal ptr&, struct As Any, ByVal cb&)

Declare Function GlobalAlloc& Lib "kernel32" (ByVal wFlags&, ByVal dwBytes&)
Declare Function GlobalFree& Lib "kernel32" (ByVal hMem&)
Declare Function GlobalLock& Lib "kernel32" (ByVal hMem&)
Declare Function GlobalUnlock& Lib "kernel32" (ByVal hMem&)

' Maintainance String, App's Title.
Public Const Ttl = "Volume Control"

Function mixeractivate() As Boolean
    'hMixer = 0
    #If Win32 Then
        ' Need To Check Out The Following Else We Can't Run.
        If Not MixerPresent Then
            Call ErrorLogWrite("ERR", "Mixer Not Present (local ID = " & defSwitchDeviceLocalID & ")")
            Exit Function
        End If
        
        If Not OpenMixer Then
            Call ErrorLogWrite("ERR", "Can't Open Mixer (local ID = " & defSwitchDeviceLocalID & ")")
            Exit Function
        End If
        
        If Not GetDeviceCapabilities Then
            Call ErrorLogWrite("ERR", "Can't get Device Capabilities (local ID = " & defSwitchDeviceLocalID & ")")
            Exit Function
        End If
        
        ' If We Got Here, Let's Get Some Mixer Info.
        GetMixerInfo
        ' Display The App.
        mixeractivate = True
        
    #Else
        ' Not 32 Bit OS.
        End
    #End If
End Function

Function MixerPresent() As Boolean

    Dim Msg$  ' For Error String.

    ' The "mixerGetNumDevs" API Will Let Us Know If There Is A Mixer Onboard.
    If mixerGetNumDevs() Then
       MixerPresent = True      ' Yes, We Have One.
    Else
       ' No Mixer. This App Is Useless.
       ' Inform The User And Terminate On Return.
       Msg = "Unable to detect a mixer."
       Msg = Msg & vbCrLf & vbCrLf
       Msg = Msg & "Terminating..."
       MsgBox Msg, vbCritical, Ttl & " - Error"
    End If

End Function

Private Function OpenMixer() As Boolean

    Dim Msg$  ' For Error String.
    
    
    ' See If We Can Open The Mixer.
    ' If Successful, The Global "hMixer" Variable Will Contain It's Handle.
    If mixerOpen(hMixer, defSwitchDeviceLocalID, 0, 0, 0) = 0 Then
       OpenMixer = True   ' Yes, We Opened The Mixer.
    Else
       ' Unable To Open The Mixer.
       ' Inform The User And Terminate On Return.
       Msg = "Unable to open mixer."
       Msg = Msg & vbCrLf & vbCrLf
       Msg = Msg & "Terminating..."
       MsgBox Msg, vbCritical, Ttl & " - Error"
    End If

End Function

Private Function GetDeviceCapabilities() As Boolean

    Dim Msg$                   ' For Error String.
    Dim MxrCaps As MIXERCAPS   ' Mixer Capabilities Structure.

    ' Query The Mixer's Capabilitie's.
    If mixerGetDevCaps(0, MxrCaps, Len(MxrCaps)) = 0 Then
       ' Only Interested In The "Destinations" Value And "Product Name".
       ' Destinations Can Be Speakers, Wave In, Voice Recognition Etc...
       Destinations = MxrCaps.cDestinations - 1
       ' Tidy Up The Pruduct Name Ready For Displaying In The Main Form's Caption.
       ProductName = Left(MxrCaps.szPname, InStr(MxrCaps.szPname, vbNullChar) - 1)
       ' Return Success.
       GetDeviceCapabilities = True
    Else
       ' Unable To Aquire Mixer Capabilites.
       ' Inform The User And Terminate On Return.
       Msg = "Unable to aquire mixer capabilities."
       Msg = Msg & vbCrLf & vbCrLf
       Msg = Msg & "Terminating..."
       MsgBox Msg, vbCritical, Ttl & " - Error"
    End If

End Function

Public Function GetControlID&(ByVal ComponentType&, ByVal ControlType&)

   ' Purpose: Return's The Requested Control ID.

   Dim hMem&
   Dim MC As MIXERCONTROL
   Dim MxrLine As MIXERLINE
   Dim MLC As MIXERLINECONTROLS

   ' Prep The MxrLine Structure.
   MxrLine.cbStruct = Len(MxrLine)
   MxrLine.dwComponentType = ComponentType  ' This Value Sent In.

   ' Get The Line Info.
   If mixerGetLineInfo(hMixer, MxrLine, MIXER_GETLINEINFOF_COMPONENTTYPE) = 0 Then
      ' Prep The MLC Structure.
      MLC.cbStruct = Len(MLC)
      MLC.dwLineID = ML.dwLineID
      MLC.dwControl = ControlType     ' This Value Sent In.
      MLC.cControls = 1
      MLC.cbmxctrl = Len(MC)

      hMem = GlobalAlloc(&H40, Len(MC))
      MLC.pamxctrl = GlobalLock(hMem)

      MC.cbStruct = Len(MC)

      ' Get The Line Control.
      If mixerGetLineControls(hMixer, MLC, MIXER_GETLINECONTROLSF_ONEBYTYPE) = 0 Then
         ' Copy The Data To The MC Structure.
         CopyStructFromPtr MC, MLC.pamxctrl, Len(MC)
         ' Return The Control ID.
         GetControlID = MC.dwControlID
      End If

      GlobalUnlock hMem
      GlobalFree hMem
   End If

End Function
