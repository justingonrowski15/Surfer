Imports _42NET.Common.Database.Helper
Imports Un4seen.Bass


Public Structure SongTags
    Public strArtist As String    '%ARTI
    Public strAlbum As String    '%ALBM
    Public strTitle As String    '%TITL
    Public strYear As String    '%YEAR
    Public strTrack As String    '%TRCK
    Public strGenre As String    '%GNRE
    Public strComment As String    '%CMNT
    Public strFormat As String    'Format.. i.e. mp3, ogg, etc
    Public strFrequency As String    'I.E. 44000khz, 48000khz, etc
    Public strBitrate As String    'I.E. 128k, 192k, etc
    Public strComposer As String    '%COMP
    Public strCopyright As String    '%COPY
    Public strSubTitle As String      '%SUBT
    Public strDiscNr As String        '%DISC

End Structure

Module modComBass_MMS

    Public Function getWaveformResolutionByLength(ByVal selDurationInMs As Long) As Integer
        Try
            If selDurationInMs <= 1000 Then
                ' less than 1 second
                getWaveformResolutionByLength = AMP3DJLib.enumWaveformResolutions.WAVEFORM_RES_MAXIMUM
            ElseIf selDurationInMs > 1000 And selDurationInMs <= 10000 Then
                ' between 1 and 10 seconds
                getWaveformResolutionByLength = AMP3DJLib.enumWaveformResolutions.WAVEFORM_RES_VERY_HIGH
            ElseIf selDurationInMs > 10000 And selDurationInMs <= 300000 Then
                ' between 10 seconds and 5 minutes
                getWaveformResolutionByLength = AMP3DJLib.enumWaveformResolutions.WAVEFORM_RES_HIGH
            ElseIf selDurationInMs > 300000 And selDurationInMs <= 900000 Then
                ' between 5 minutes and 30 minutes
                getWaveformResolutionByLength = AMP3DJLib.enumWaveformResolutions.WAVEFORM_RES_MIDDLE
            Else
                ' above 30 minutes
                getWaveformResolutionByLength = AMP3DJLib.enumWaveformResolutions.WAVEFORM_RES_LOW
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "getWaveformResolutionByLength: " & ex.ToString)
        End Try

    End Function

End Module

Module modComBass_Tags
    Public Declare Function Read_tags Lib "tags.dll" Alias "TAGS_Read" (ByVal handle As Long, ByVal fmt As String) As Long
    Public Declare Function Read_tags_error Lib "tags.dll" Alias "TAGS_GetLastErrorDesc" () As Long
    Public Declare Function Read_tags_version Lib "tags.dll" Alias "TAGS_GetVersion" () As Long

    '/Function Gets tags from specified Bass Stream
    Public Function GetTags(ByVal StreamHandle As Long) As SongTags
        Try
            Exit Function

            With GetTags
                .strArtist = Read_tags(StreamHandle, "%ARTI")
                .strAlbum = Read_tags(StreamHandle, "%ALBM")
                .strTitle = Read_tags(StreamHandle, "%TITL")
                .strYear = Read_tags(StreamHandle, "%YEAR")
                .strTrack = Read_tags(StreamHandle, "%TRCK")
                .strGenre = Read_tags(StreamHandle, "%GNRE")
                .strComment = Read_tags(StreamHandle, "%CMNT")

                .strComposer = Read_tags(StreamHandle, "%COMP")
                .strCopyright = Read_tags(StreamHandle, "%COPY")
                .strSubTitle = Read_tags(StreamHandle, "%SUBT")
                .strDiscNr = Read_tags(StreamHandle, "%DISC")
            End With

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetTags: " & ex.ToString)
        End Try
    End Function

    '/Function Gets tags from specified File (Assumes Bass is present)
    'Public Function GetTagsFromFile(ByVal PathToFile As String) As SongTags

    '    Dim StreamHold As Long
    '    Try
    '        StreamHold = Bass.BASS_StreamCreateFile(False, StrPtr(PathToFile), 0, 0, 0)

    '        Exit Function
    '        With GetTagsFromFile
    '            .strArtist = Read_tags(StreamHold, "%ARTI")
    '            .strAlbum = Read_tags(StreamHold, "%ALBM")
    '            .strTitle = Read_tags(StreamHold, "%TITL")
    '            .strYear = Read_tags(StreamHold, "%YEAR")
    '            .strTrack = Read_tags(StreamHold, "%TRCK")
    '            .strGenre = Read_tags(StreamHold, "%GNRE")
    '            .strComment = Read_tags(StreamHold, "%CMNT")

    '            .strComposer = Read_tags(StreamHold, "%COMP")
    '            .strCopyright = Read_tags(StreamHold, "%COPY")
    '            .strSubTitle = Read_tags(StreamHold, "%SUBT")
    '            .strDiscNr = Read_tags(StreamHold, "%DISC")
    '        End With 'GetTagsFromFile
    '    Catch ex As Exception
    '        clsComLog.ErrorLogWrite("", "GetTagsFromFile: " & ex.ToString)
    '    End Try
    'End Function
End Module


Module modComBass_TimeFunctions

    Public Function GetShortTimeFromMilliseconds(ByVal Milliseconds As Long) As String
        Return Format(DateAdd("s", Milliseconds / 1000, "00:00"), "mm:ss")
    End Function
End Module

Module modComBass24_OwnFunctions
    Dim info As New Un4seen.Bass.BASS_CHANNELINFO

    Public TempStreamHandleForMSLength As Long

    Private Declare Function VarPtr Lib "msvbvm60.dll" Alias "VarPtr" (ByVal lpObject As String) As Integer

    Function StrPtr(ByVal x As String) As Integer
        Return VarPtr(x)
    End Function

    Public Function HiWord(ByVal lParam As Long) As Long
        Try

            ' This is the HIWORD of the lParam:
            Return lParam \ &H10000 And &HFFFF&

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "HiWord: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function GetInfosWithAttention_Universal(ByVal pflDevice As Integer, ByVal playFile As String) As String

        Dim strReturn As String
        Dim infoHandle As Long
        Dim thisSampleRate As Long
        Dim sampleRateAttention As String

        Try
            strReturn = ""
            sampleRateAttention = ""
            Call Bass.BASS_SetDevice(pflDevice)
            infoHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)

            thisSampleRate = GetFrequency(infoHandle)
            If thisSampleRate <> defEncoderSampleRate Then sampleRateAttention = "!!!"

            strReturn = sampleRateAttention & " " & thisSampleRate & "Hz " & GetBits(infoHandle) & " bit " & GetMode(infoHandle) & " " & GetBassSoundType(infoHandle) & " " & GetBitrate(infoHandle)

            Return strReturn

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetInfosWithAttention_Universal: " & ex.ToString)
            Return "no sound info"
        Finally
            Call Bass.BASS_StreamFree(infoHandle)
        End Try
    End Function

    Public Function GetInfosWithAttention_Short_Universal(ByVal p_pflDevice As Integer,
                                                          ByVal p_playFile As String,
                                                          Optional p_isSong As Boolean = False,
                                                          Optional p_songID As Integer = -1) As String

        Dim l_fName As String = "GetInfosWithAttention_Short_Universal()"
        Dim l_strReturn As String = String.Empty
        Dim l_infoHandle As Integer = 0
        Dim l_SamplingFreq As Long = 0
        Dim l_SamplingBit As Integer = 0
        Dim l_mode As String = String.Empty
        Dim l_type As String = String.Empty
        Dim l_bitrate As String = String.Empty

        Try
            'If pflDevice > -1 Then Call Bass.BASS_SetDevice(pflDevice)

            l_infoHandle = Bass.BASS_StreamCreateFile(p_playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)

            l_SamplingFreq = GetFrequency(l_infoHandle)
            l_SamplingBit = Convert.ToInt32(GetBits(l_infoHandle))
            l_mode = GetMode(l_infoHandle)
            l_type = GetBassSoundType(l_infoHandle)
            l_bitrate = GetBitrate(l_infoHandle)

            l_strReturn = l_SamplingFreq & "Hz " & l_SamplingBit & " bit " & l_mode & " " & l_type & " " & l_bitrate

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex.ToString(), ex)
            l_strReturn = "no sound info"
        Finally
            Bass.BASS_StreamFree(l_infoHandle)
        End Try
        Return l_strReturn
    End Function
    ''' <summary>
    ''' This function gets the song from file, and write songs data to database like BPM, Bitrate,...
    ''' </summary>
    ''' <param name="p_playFile"></param>
    ''' <param name="p_songID"></param>
    ''' <param name="p_needNoPlay"></param>
    Public Sub SetSongFormatInfosForDb(ByVal p_playFile As String,
                                   ByVal p_songID As Integer,
                                   Optional p_needNoPlay As Boolean = False)

        Dim l_fName As String = "SetSongFormatInfosForDb()"
        Dim l_strReturn As String = String.Empty
        Dim l_infoHandle As Integer = 0
        Dim l_SamplingFreq As Double = 0
        Dim l_SamplingBit As Integer = 0
        Dim l_mode As String = String.Empty
        Dim l_type As String = String.Empty
        Dim l_bitrateSingle As Single = 0
        Dim l_bitrateInteger As Integer = 0
        Dim l_BPM As Single = 0
        Dim l_volGlobal As Single = 0
        Dim l_tempoCalc As Single = 0
        Dim l_tempoPitch As Single = 0
        Dim l_tempoFreq As Single = 0
        Dim l_db_hepler As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper

        Try

            l_infoHandle = Bass.BASS_StreamCreateFile(p_playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)

            l_SamplingFreq = GetFrequency(l_infoHandle) / 1000
            l_SamplingBit = CInt(GetBits(l_infoHandle))
            l_mode = GetMode(l_infoHandle)
            l_type = GetBassSoundType(l_infoHandle)

            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_BITRATE, l_bitrateSingle)
            Integer.TryParse(l_bitrateSingle.ToString("F0"), l_bitrateInteger)
            ''BPM
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_BPM, l_BPM)
            If l_BPM <= 0 Then
                l_BPM = Application.GlobalVariables.songsDict(p_songID).Bpm
            End If
            ''Volume
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_VOL_GLOBAL, l_volGlobal)
            If l_volGlobal <= 0 Then
                l_volGlobal = Application.GlobalVariables.songsDict(p_songID).Volume
            End If
            ''TempoCalc
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO, l_tempoCalc)
            If l_tempoCalc <= 0 Then
                l_tempoCalc = Application.GlobalVariables.songsDict(p_songID).TempoCalc
            End If
            ''TempoPitch
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_PITCH, l_tempoPitch)
            If l_tempoPitch <= 0 Then
                l_tempoPitch = Application.GlobalVariables.songsDict(p_songID).TempoPitch
            End If
            ''TempoFreq
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_FREQ, l_tempoFreq)
            If l_tempoFreq <= 0 Then
                l_tempoFreq = Application.GlobalVariables.songsDict(p_songID).TempoFreq
            End If

            ''Format String
            l_strReturn = l_SamplingFreq & " kHz " & l_SamplingBit & " bit " & l_mode & " " & l_type & ", " & l_bitrateInteger & " kbps"

            ''Upload data to DB
            Application.GlobalVariables.songsDict(p_songID).Format = Trim(l_strReturn)
            Application.GlobalVariables.songsDict(p_songID).FormatSamplingFreq = l_SamplingFreq
            Application.GlobalVariables.songsDict(p_songID).FormatSamplingBit = l_SamplingBit
            Application.GlobalVariables.songsDict(p_songID).FormatMode = l_mode
            Application.GlobalVariables.songsDict(p_songID).FormatType = l_type
            Application.GlobalVariables.songsDict(p_songID).FormatBitrate = l_bitrateInteger
            Application.GlobalVariables.songsDict(p_songID).Bpm = CInt(l_BPM)
            Application.GlobalVariables.songsDict(p_songID).Volume = CInt(l_volGlobal)
            Application.GlobalVariables.songsDict(p_songID).TempoCalc = CInt(l_tempoCalc)
            Application.GlobalVariables.songsDict(p_songID).TempoPitch = CInt(l_tempoPitch)
            Application.GlobalVariables.songsDict(p_songID).TempoFreq = CInt(l_tempoFreq)
            'If p_needNoPlay = True Then
            '    Application.GlobalVariables.songsDict(p_songID).NoPlay=1
            'End If

            Application.GlobalVariables.songsDict(p_songID).CommitDirtyChangesToDb(l_db_hepler)
            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fName,
                                          "New song sound format was updated in Database with ID:" & p_songID)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex.ToString(), ex)
        Finally
            Bass.BASS_StreamFree(l_infoHandle)
        End Try
    End Sub

    Public Sub SetJingleFormatInfosForDb(ByVal p_playFile As String,
                                         ByVal p_jingleID As Integer,
                                         Optional p_needNoPlay As Boolean = False)

        Dim l_fName As String = "SetJingleFormatInfosForDb()"
        Dim l_strReturn As String = String.Empty
        Dim l_infoHandle As Integer = 0
        Dim l_SamplingFreq As Double = 0
        Dim l_SamplingBit As Integer = 0
        Dim l_mode As String = String.Empty
        Dim l_type As String = String.Empty
        Dim l_bitrateSingle As Single = 0
        Dim l_bitrateInteger As Integer = 0
        Dim l_BPM As Single = 0
        Dim l_volGlobal As Single = 0
        Dim l_tempoCalc As Single = 0
        Dim l_tempoPitch As Single = 0
        Dim l_tempoFreq As Single = 0
        Dim l_db_hepler As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper

        Try

            l_infoHandle = Bass.BASS_StreamCreateFile(p_playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)

            l_SamplingFreq = GetFrequency(l_infoHandle) / 1000
            l_SamplingBit = CInt(GetBits(l_infoHandle))
            l_mode = GetMode(l_infoHandle)
            l_type = GetBassSoundType(l_infoHandle)

            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_BITRATE, l_bitrateSingle)
            Integer.TryParse(l_bitrateSingle.ToString("F0"), l_bitrateInteger)
            ''BPM
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_BPM, l_BPM)
            If l_BPM <= 0 Then
                l_BPM = Application.GlobalVariables.jinglesDict(p_jingleID).Bpm
            End If
            ''Volume
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_VOL_GLOBAL, l_volGlobal)
            If l_volGlobal <= 0 Then
                l_volGlobal = Application.GlobalVariables.jinglesDict(p_jingleID).Volume
            End If
            ''TempoCalc
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO, l_tempoCalc)
            If l_tempoCalc <= 0 Then
                l_tempoCalc = Application.GlobalVariables.jinglesDict(p_jingleID).TempoCalc
            End If
            ''TempoPitch
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_PITCH, l_tempoPitch)
            If l_tempoPitch <= 0 Then
                l_tempoPitch = Application.GlobalVariables.jinglesDict(p_jingleID).TempoPitch
            End If
            ''TempoFreq
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_FREQ, l_tempoFreq)
            If l_tempoFreq <= 0 Then
                l_tempoFreq = Application.GlobalVariables.jinglesDict(p_jingleID).TempoFreq
            End If

            ''Format String
            l_strReturn = l_SamplingFreq & " kHz " & l_SamplingBit & " bit " & l_mode & " " & l_type & ", " & l_bitrateInteger & " kbps"

            ''Upload data to DB
            Application.GlobalVariables.jinglesDict(p_jingleID).Format = Trim(l_strReturn)
            Application.GlobalVariables.jinglesDict(p_jingleID).FormatSamplingFreq = l_SamplingFreq
            Application.GlobalVariables.jinglesDict(p_jingleID).FormatSamplingBit = l_SamplingBit
            Application.GlobalVariables.jinglesDict(p_jingleID).FormatMode = l_mode
            Application.GlobalVariables.jinglesDict(p_jingleID).FormatType = l_type
            Application.GlobalVariables.jinglesDict(p_jingleID).FormatBitrate = l_bitrateInteger
            Application.GlobalVariables.jinglesDict(p_jingleID).Bpm = CInt(l_BPM)
            Application.GlobalVariables.jinglesDict(p_jingleID).Volume = CInt(l_volGlobal)
            Application.GlobalVariables.jinglesDict(p_jingleID).TempoCalc = CInt(l_tempoCalc)
            Application.GlobalVariables.jinglesDict(p_jingleID).TempoPitch = CInt(l_tempoPitch)
            Application.GlobalVariables.jinglesDict(p_jingleID).TempoFreq = CInt(l_tempoFreq)
            'If p_needNoPlay = True Then
            '    Application.GlobalVariables.songsDict(p_songID).NoPlay=1
            'End If

            ''TODO change to dirtyChanges
            ''Application.GlobalVariables.jinglesDict(p_jingleID).CommitDirtyChangesToDb(l_db_hepler)
            Application.GlobalVariables.jinglesDict(p_jingleID).CommitChangesToDb(l_db_hepler)
            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fName,
                                          "New jingles sound format was updated in Database with ID:" & p_jingleID)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex.ToString(), ex)
        Finally
            Bass.BASS_StreamFree(l_infoHandle)
        End Try
    End Sub

    Public Sub SetCommercialFormatInfosForDb(ByVal p_playFile As String,
                                         ByVal p_commercialID As Integer,
                                         Optional p_needNoPlay As Boolean = False)

        Dim l_fName As String = "SetCommercialFormatInfosForDb()"
        Dim l_strReturn As String = String.Empty
        Dim l_infoHandle As Integer = 0
        Dim l_SamplingFreq As Double = 0
        Dim l_SamplingBit As Integer = 0
        Dim l_mode As String = String.Empty
        Dim l_type As String = String.Empty
        Dim l_bitrateSingle As Single = 0
        Dim l_bitrateInteger As Integer = 0
        Dim l_BPM As Single = 0
        Dim l_volGlobal As Single = 0
        Dim l_tempoCalc As Single = 0
        Dim l_tempoPitch As Single = 0
        Dim l_tempoFreq As Single = 0
        Dim l_db_hepler As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper

        Try

            l_infoHandle = Bass.BASS_StreamCreateFile(p_playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)

            l_SamplingFreq = GetFrequency(l_infoHandle) / 1000
            l_SamplingBit = CInt(GetBits(l_infoHandle))
            l_mode = GetMode(l_infoHandle)
            l_type = GetBassSoundType(l_infoHandle)

            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_BITRATE, l_bitrateSingle)
            Integer.TryParse(l_bitrateSingle.ToString("F0"), l_bitrateInteger)
            ''BPM
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_BPM, l_BPM)
            If l_BPM <= 0 Then
                l_BPM = Application.GlobalVariables.commercialsDict(p_commercialID).Bpm
            End If
            ''Volume
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_VOL_GLOBAL, l_volGlobal)
            If l_volGlobal <= 0 Then
                l_volGlobal = Application.GlobalVariables.commercialsDict(p_commercialID).Volume
            End If
            ''TempoCalc
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO, l_tempoCalc)
            If l_tempoCalc <= 0 Then
                l_tempoCalc = Application.GlobalVariables.commercialsDict(p_commercialID).TempoCalc
            End If
            ''TempoPitch
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_PITCH, l_tempoPitch)
            If l_tempoPitch <= 0 Then
                l_tempoPitch = Application.GlobalVariables.commercialsDict(p_commercialID).TempoPitch
            End If
            ''TempoFreq
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_FREQ, l_tempoFreq)
            If l_tempoFreq <= 0 Then
                l_tempoFreq = Application.GlobalVariables.commercialsDict(p_commercialID).TempoFreq
            End If

            ''Format String
            l_strReturn = l_SamplingFreq & " kHz " & l_SamplingBit & " bit " & l_mode & " " & l_type & ", " & l_bitrateInteger & " kbps"

            ''Upload data to DB
            Application.GlobalVariables.commercialsDict(p_commercialID).Format = Trim(l_strReturn)
            Application.GlobalVariables.commercialsDict(p_commercialID).FormatSamplingFreq = l_SamplingFreq
            Application.GlobalVariables.commercialsDict(p_commercialID).FormatSamplingBit = l_SamplingBit
            Application.GlobalVariables.commercialsDict(p_commercialID).FormatMode = l_mode
            Application.GlobalVariables.commercialsDict(p_commercialID).FormatType = l_type
            Application.GlobalVariables.commercialsDict(p_commercialID).FormatBitrate = l_bitrateInteger
            Application.GlobalVariables.commercialsDict(p_commercialID).Bpm = CInt(l_BPM)
            Application.GlobalVariables.commercialsDict(p_commercialID).Volume = CInt(l_volGlobal)
            Application.GlobalVariables.commercialsDict(p_commercialID).TempoCalc = CInt(l_tempoCalc)
            Application.GlobalVariables.commercialsDict(p_commercialID).TempoPitch = CInt(l_tempoPitch)
            Application.GlobalVariables.commercialsDict(p_commercialID).TempoFreq = CInt(l_tempoFreq)
            'If p_needNoPlay = True Then
            '    Application.GlobalVariables.songsDict(p_songID).NoPlay=1
            'End If

            ''TODO change to dirtyChanges
            ''Application.GlobalVariables.commercialsDict(p_commercialID).CommitDirtyChangesToDb(l_db_hepler)
            Application.GlobalVariables.commercialsDict(p_commercialID).CommitChangesToDb(l_db_hepler)
            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fName,
                                          "New commercial sound format was updated in Database with ID:" & p_commercialID)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex.ToString(), ex)
        Finally
            Bass.BASS_StreamFree(l_infoHandle)
        End Try
    End Sub
    Public Sub SetVoiceFormatInfosForDb(ByVal p_playFile As String,
                                         ByVal p_voiceID As Integer,
                                         Optional p_needNoPlay As Boolean = False)

        Dim l_fName As String = "SetVoiceFormatInfosForDb()"
        Dim l_strReturn As String = String.Empty
        Dim l_infoHandle As Integer = 0
        Dim l_SamplingFreq As Double = 0
        Dim l_SamplingBit As Integer = 0
        Dim l_mode As String = String.Empty
        Dim l_type As String = String.Empty
        Dim l_bitrateSingle As Single = 0
        Dim l_bitrateInteger As Integer = 0
        Dim l_BPM As Single = 0
        Dim l_volGlobal As Single = 0
        Dim l_tempoCalc As Single = 0
        Dim l_tempoPitch As Single = 0
        Dim l_tempoFreq As Single = 0
        Dim l_db_hepler As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper

        Try

            l_infoHandle = Bass.BASS_StreamCreateFile(p_playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)

            l_SamplingFreq = GetFrequency(l_infoHandle) / 1000
            l_SamplingBit = CInt(GetBits(l_infoHandle))
            l_mode = GetMode(l_infoHandle)
            l_type = GetBassSoundType(l_infoHandle)

            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_BITRATE, l_bitrateSingle)
            Integer.TryParse(l_bitrateSingle.ToString("F0"), l_bitrateInteger)
            ''BPM
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_BPM, l_BPM)
            If l_BPM <= 0 Then
                l_BPM = Application.GlobalVariables.voicesDict(p_voiceID).Bpm
            End If
            ''Volume
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_MUSIC_VOL_GLOBAL, l_volGlobal)
            If l_volGlobal <= 0 Then
                l_volGlobal = Application.GlobalVariables.voicesDict(p_voiceID).Volume
            End If
            ''TempoCalc
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO, l_tempoCalc)
            If l_tempoCalc <= 0 Then
                l_tempoCalc = Application.GlobalVariables.voicesDict(p_voiceID).TempoCalc
            End If
            ''TempoPitch
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_PITCH, l_tempoPitch)
            If l_tempoPitch <= 0 Then
                l_tempoPitch = Application.GlobalVariables.voicesDict(p_voiceID).TempoPitch
            End If
            ''TempoFreq
            Bass.BASS_ChannelGetAttribute(l_infoHandle, BASSAttribute.BASS_ATTRIB_TEMPO_FREQ, l_tempoFreq)
            If l_tempoFreq <= 0 Then
                l_tempoFreq = Application.GlobalVariables.voicesDict(p_voiceID).TempoFreq
            End If

            ''Format String
            l_strReturn = l_SamplingFreq & " kHz " & l_SamplingBit & " bit " & l_mode & " " & l_type & ", " & l_bitrateInteger & " kbps"

            ''Upload data to DB
            Application.GlobalVariables.voicesDict(p_voiceID).Format = Trim(l_strReturn)
            Application.GlobalVariables.voicesDict(p_voiceID).FormatSamplingFreq = l_SamplingFreq
            Application.GlobalVariables.voicesDict(p_voiceID).FormatSamplingBit = l_SamplingBit
            Application.GlobalVariables.voicesDict(p_voiceID).FormatMode = l_mode
            Application.GlobalVariables.voicesDict(p_voiceID).FormatType = l_type
            Application.GlobalVariables.voicesDict(p_voiceID).FormatBitrate = l_bitrateInteger
            Application.GlobalVariables.voicesDict(p_voiceID).Bpm = CInt(l_BPM)
            Application.GlobalVariables.voicesDict(p_voiceID).Volume = CInt(l_volGlobal)
            Application.GlobalVariables.voicesDict(p_voiceID).TempoCalc = CInt(l_tempoCalc)
            Application.GlobalVariables.voicesDict(p_voiceID).TempoPitch = CInt(l_tempoPitch)
            Application.GlobalVariables.voicesDict(p_voiceID).TempoFreq = CInt(l_tempoFreq)
            'If p_needNoPlay = True Then
            '    Application.GlobalVariables.songsDict(p_songID).NoPlay=1
            'End If

            ''TODO change to dirtyChanges
            ''Application.GlobalVariables.voicesDict(p_voiceID).CommitDirtyChangesToDb(l_db_hepler)
            Application.GlobalVariables.voicesDict(p_voiceID).CommitChangesToDb(l_db_hepler)
            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fName,
                                          "New voice sound format was updated in Database with ID:" & p_voiceID)
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex.ToString(), ex)
        Finally
            Bass.BASS_StreamFree(l_infoHandle)
        End Try
    End Sub

    'Returns - Playing position in seconds of a stream (not for music)
    Public Function GetPlayingPos(ByVal handle As Integer) As Double
        Return Bass.BASS_ChannelBytes2Seconds(handle, Bass.BASS_ChannelGetPosition(handle))
    End Function

    Public Function GetMSPlayingPos(ByVal p_handle As Integer) As Long
        Return CLng(Math.Round(1000 * GetPlayingPos(p_handle), 0))
    End Function

    'Returns - Total duration in seconds of stream/music
    Public Function GetDuration(ByVal handle As Integer) As Double
        Return Bass.BASS_ChannelBytes2Seconds(handle, Bass.BASS_ChannelGetLength(handle, BASSMode.BASS_POS_BYTE))
    End Function
    ' Returns the duration in miliseconds of the sound refereneced by the handle passed to the function 
    Public Function GetMSDuration(ByVal handle As Integer) As Long
        Return CLng(Math.Round(1000 * GetDuration(handle), 0))
    End Function

    Public Function GetSoundLengthDbl(ByRef playFile As String) As Double
        Dim TempStreamHandle As Integer
        Dim dblReturn As Double
        Try
            TempStreamHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)
            dblReturn = GetDuration(TempStreamHandle)

            Return dblReturn
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetSoundLengthDbl: " & ex.ToString)
            Return 0
        Finally
            Call Bass.BASS_StreamFree(TempStreamHandle)
        End Try
    End Function

    Public Function GetSoundMSLength(ByRef playFile As String) As Long
        Return CLng(Math.Round(1000 * GetSoundLengthDbl(playFile), 0))
    End Function


    Public Function GetSoundType(ByRef playFile As String) As String
        Dim TempStreamHandle As Integer = -1
        Dim strReturn As String = String.Empty
        Try
            TempStreamHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)
            strReturn = GetBassSoundType(TempStreamHandle)

            Return strReturn
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetSoundType: " & ex.ToString)
            Return ""
        Finally
            Call Bass.BASS_StreamFree(TempStreamHandle)
        End Try
    End Function

    'Returns - 'Stereo'/'Mono' or 'MultiChannel'
    Public Function GetMode(ByVal handle As Integer) As String
        Try

            Call Bass.BASS_ChannelGetInfo(handle, info)
            Select Case info.chans
                Case 1 : Return "Mono"
                Case 2 : Return "Stereo"
                Case Else : Return info.chans & " Channel"
            End Select
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetMode: " & ex.ToString)
            Return String.Empty
        End Try
    End Function

    Public Function GetSoundCardName(ByVal selDevice As Integer) As String
        Try
            Dim devInfo As New Un4seen.Bass.BASS_DEVICEINFO

            Bass.BASS_GetDeviceInfo(selDevice, devInfo)
            Return devInfo.name
            'Return "GetSoundCardName: Not working yet device: " & selDevice

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetSoundCardName: " & ex.ToString)
            Return ""
        End Try
    End Function

    'Returns - 8/16 bits
    Public Function GetBits(ByVal handle As Integer) As Byte
        Try
            'Return 16
            Bass.BASS_ChannelGetInfo(handle, info)
            Return IIf(info.flags And BASSFlag.BASS_SAMPLE_8BITS, 8, 16)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetBits: " & ex.ToString)
            Return 0
        End Try
    End Function

    'Returns - Sample Rate [Frequency]
    Public Function GetFrequency(ByVal handle As Integer) As Integer
        Try

            Dim freq As Single = 0
            Bass.BASS_ChannelGetAttribute(handle, BASSAttribute.BASS_ATTRIB_FREQ, freq)
            Return CInt(freq)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetFrequency: " & ex.ToString)
            Return 0
        End Try
    End Function

    'Returns - Kilo Bits Per Second
    Public Function GetBitsPerSecond(ByVal handle As Long, ByVal FileLength As Long) As Long
        Try
            Return CInt(((FileLength * 8) / GetDuration(handle)) / 1000)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetBitsPerSecond: " & ex.ToString)
            Return 0
        End Try
    End Function

    'Returns - Type
    Public Function GetBassSoundType(ByVal handle As Long) As String

        Dim strReturn As String
        Try

            Call Bass.BASS_ChannelGetInfo(handle, info)

            Select Case info.ctype    '.ctype_Renamed
                Case BASSChannelType.BASS_CTYPE_STREAM_FLAC_OGG       '.BASS_CTYPE_STREAM_OGG
                    strReturn = "Flac Ogg Vorbis"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP1
                    strReturn = "MP1"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP2
                    strReturn = "MP2"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP3
                    strReturn = "MP3"
                Case BASSChannelType.BASS_CTYPE_STREAM_AIFF
                    strReturn = "Audio IFF"
                Case BASSChannelType.BASS_CTYPE_STREAM_WAV_PCM
                    strReturn = "Windows PCM"
                Case BASSChannelType.BASS_CTYPE_STREAM_WAV_FLOAT
                    strReturn = "Wav Float"
                Case BASSChannelType.BASS_CTYPE_STREAM_WAV
                    strReturn = "Wav"
                Case BASSChannelType.BASS_CTYPE_STREAM_FLAC
                    strReturn = "Flac"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP4
                    strReturn = "MP4"
                Case BASSChannelType.BASS_CTYPE_STREAM_OGG
                    strReturn = "Ogg Vorbis"
                Case BASSChannelType.BASS_CTYPE_STREAM_OPUS
                    strReturn = "Opus"
                Case BASSChannelType.BASS_CTYPE_UNKNOWN
                    strReturn = "Unknown"
                Case Else
                    strReturn = String.Empty
                    'Case BASS_CHANNEL_STREAM_FLAC
                    'GetType = "Free Lossless Audio Codec"
            End Select

            Return strReturn
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetBassSoundType: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetSoundExtension(ByVal playFile As String) As String

        Dim TempStreamHandle As Integer
        Dim TempExtension As String

        Try
            TempStreamHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_DECODE)
            Call Bass.BASS_ChannelGetInfo(TempStreamHandle, info)

            Select Case info.ctype
                Case BASSChannelType.BASS_CTYPE_STREAM_OGG
                    TempExtension = "ogg"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP1
                    TempExtension = "mp1"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP2
                    TempExtension = "mp2"
                Case BASSChannelType.BASS_CTYPE_STREAM_MP3
                    TempExtension = "mp3"
                Case BASSChannelType.BASS_CTYPE_STREAM_AIFF
                    TempExtension = "aif"
                Case BASSChannelType.BASS_CTYPE_STREAM_WAV_PCM
                    TempExtension = "wav"
                Case BASSChannelType.BASS_CTYPE_STREAM_WAV_FLOAT
                    TempExtension = "wav"
                Case BASSChannelType.BASS_CTYPE_STREAM_WAV
                    TempExtension = "wav"
                    'Case BASS_CHANNEL_STREAM_FLAC
                    'TempExtension = "flac"
                Case Else
                    TempExtension = "els"
            End Select

            Return TempExtension
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetSoundExtension: " & ex.ToString)
            Return ""
        Finally
            Call Bass.BASS_StreamFree(TempStreamHandle)
        End Try
    End Function

    Public Function GetBitrate(ByVal handle As Long) As String

        Dim length As Long, time As Long, floatposition As Long
        Dim tmpBitrate As Double

        Try
            length = Bass.BASS_StreamGetFilePosition(handle, BASSStreamFilePosition.BASS_FILEPOS_END)
            time = Bass.BASS_ChannelGetLength(handle)
            floatposition = Bass.BASS_ChannelBytes2Seconds(handle, time)

            tmpBitrate = (length / (125 * floatposition)) + 0.5

            Select Case True
                Case tmpBitrate > 340
                    Return ""
                Case Math.Abs(tmpBitrate - 320) < 20
                    Return ", 320 Kbps"
                Case Math.Abs(tmpBitrate - 256) < 20
                    Return ", 256 Kbps"
                Case Math.Abs(tmpBitrate - 224) < 20
                    Return ", 224 Kbps"
                Case Math.Abs(tmpBitrate - 192) < 20
                    Return ", 192 Kbps"
                Case Math.Abs(tmpBitrate - 128) < 20
                    Return ", 128 Kbps"
                Case Math.Abs(tmpBitrate - 112) < 16
                    Return ", 112 Kbps"
                Case Math.Abs(tmpBitrate - 96) < 15
                    Return ", 96 Kbps"
                Case Math.Abs(tmpBitrate - 80) < 15
                    Return ", 80 Kbps"
                Case Math.Abs(tmpBitrate - 64) < 10
                    Return ", 64 Kbps"
                Case Math.Abs(tmpBitrate - 56) < 10
                    Return ", 56 Kbps"
                Case Math.Abs(tmpBitrate - 48) < 10
                    Return ", 48 Kbps"
                Case tmpBitrate < 40
                    Return "< 40 Kbps"
                Case Else : Return tmpBitrate
            End Select
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "GetBitrate: " & ex.ToString)
            Return ""
        End Try
    End Function
End Module

Module modComPlayPFL
    Public SPflHandle As Integer
    Public isPFLOn As Boolean
    Public currentPflLength As Long
    Public currentPflPosition As Long

    Public currentPreservedPFLFlag As String
    Public currentPreservedPFLSoundID As Long
    Public currentPreservedPFLTitle As String
    Public currentPreservedPFLFile As String

    Public currentPreservedPFLIntro As Double
    Public currentPreservedPFLNextCue As Double
    Public currentPreservedPFLVolume As Integer


End Module