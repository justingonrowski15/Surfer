Attribute VB_Name = "modDialog"
Public Type channel

    strFileName As String       'Current Filename
    intStatus As Integer        'Status of stream (0=Closed, 1=Opened, 2=Playing, 3=Paused)
    bFloat As Boolean           'Whether stream is floating point decode
    bDecode As Boolean          'Whether stream is a decode stream
    lngChan As Long             'Handle of the channel
    lngLength As Long           'Length of the channel
    intMedia As Integer         'Type of stream (0=Closed, 1=Stream, 2=CD)

End Type

Public Type ChannelInfo

    lngType As Long             'Type of stream, MP3, OGG etc.
    intBitrate As Integer       'Bitrate
    lngFrequency As Long        'Frequency
    lngChannels As Long         'Channels
    
End Type

Public Function GetInfo(Bass_Channel As channel) As ChannelInfo
    
    Dim BASSInfo As BASS_CHANNELINFO
    Dim ChanInfo As ChannelInfo
    
    BASS_ChannelGetInfo Bass_Channel.lngChan, BASSInfo
    
    ChanInfo.lngChannels = BASSInfo.chans
    ChanInfo.lngFrequency = BASSInfo.freq
    ChanInfo.lngType = BASSInfo.ctype
    
    ChanInfo.intBitrate = Int((FileLen(Bass_Channel.strFileName) / _
                            BASS_ChannelBytes2Seconds(Bass_Channel.lngChan, Bass_Channel.lngLength)) / 125)

    GetInfo = ChanInfo

End Function

Public Sub DivideText(ByVal inputText As String, _
                        ByVal divTitle As String, ByVal divVersion As String, ByVal divExtID As String, _
                        ByRef performer As String, ByRef title As String, ByRef version As String, ByRef extID As String)

On Error GoTo ErrorHandler
        
    Dim pos As Long
    
    Dim thisPerformer As String
    Dim thisTitle As String
    Dim thisVersion As String
    Dim thisExtID As String
    
    Dim versionFound As Boolean
    
    divTitle = Trim(divTitle)
    divVersion = Trim(divVersion)
    divExtID = Trim(divExtID)
    
    ' if none divider setted, fill only title
    If Len(divTitle) = 0 And Len(divVersion) = 0 And Len(divExtID) Then
        title = inputText
        Exit Sub
    End If

    ' Get the text before divTitle.
    pos = InStr(inputText, divTitle)
    If pos = 0 Then
        ' dividerTitle is missing. Set performer = "".
        thisPerformer = ""
    Else
        ' Set performer.
        thisPerformer = Trim(Left$(inputText, pos - 1))

        ' Remove up to target1 from the string.
        inputText = Mid$(inputText, pos + Len(divTitle))
    End If
    
    ' if filled only first divider
    If divVersion = "" And divExtID = "" Then
        performer = thisPerformer
        title = inputText
        version = ""
        extID = ""
        Exit Sub
    End If
     
    ' Get the text before divVersion.
    pos = InStr(inputText, divVersion)
    If pos = 0 Then
        If Len(divExtID) > 0 Then
            ' Get the text before divExtID.
            pos = InStr(inputText, divExtID)
            If pos > 0 Then
                thisTitle = Trim(Left$(inputText, pos - 1))
            Else
                ' target2 is missing
                thisTitle = inputText
            End If
        Else
            thisTitle = inputText
        End If
    Else
        If Len(divVersion) > 0 Then
            ' Set title.
            thisTitle = Trim(Left$(inputText, pos - 1))
            versionFound = True
        Else
            'thisTitle = inputText
            ' Get the text before divExtID.
            pos = InStr(inputText, divExtID)
            If pos > 0 Then
                thisTitle = Trim(Left$(inputText, pos - 1))
            Else
                ' target2 is missing
                thisTitle = inputText
            End If
        End If
        
        ' Remove up to target2 from the string.
        inputText = Mid$(inputText, pos + Len(divVersion))
    End If
    
    ' if filled divTitle and divVersion
    If divExtID = "" Then
        performer = thisPerformer
        title = thisTitle
        If pos > 0 Then
            version = inputText
            version = Trim(Replace$(inputText, ")", ""))
        Else
            version = ""
        End If
        extID = ""
        Exit Sub
    End If
    
    ' Get the text before divExtID.
    pos = InStr(inputText, divExtID)
    If pos = 0 Then
        ' target3 is missing. Set version = "".
        If versionFound = True Then thisVersion = inputText
    Else
        ' Set version.
        If versionFound = True Then thisVersion = Left$(inputText, pos - 1)

        ' Remove up to target3 from the string.
        inputText = Mid$(inputText, pos + Len(divExtID))
    End If
    
    performer = thisPerformer
    title = thisTitle
    version = Trim(Replace$(thisVersion, ")", ""))
    If pos > 0 Then extID = inputText
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SSource DivideText: " & Err.Number & "  " & Err.Description)
End Sub
