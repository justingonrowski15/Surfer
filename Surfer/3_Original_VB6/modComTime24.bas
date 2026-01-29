Attribute VB_Name = "modComTime24"
Option Explicit

Dim info As BASS_CHANNELINFO

Private Type SYSTEMTIME
 wYear As Integer
 wMonth As Integer
 wDayOfWeek As Integer
 wDay As Integer
 wHour As Integer
 wMinute As Integer
 wSecond As Integer
 wMilliseconds As Integer
End Type

Public TempStreamHandleForMSLength As Long

Private Declare Sub GetSystemTime Lib "kernel32.dll" (lpSystemTime As SYSTEMTIME)

Private theTime As SYSTEMTIME
Private theTime2 As SYSTEMTIME


Public Function checkMMSVersion(ByVal componentIS As String, versionString As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim blnReturnValue As Boolean
    Dim thisVersionStringArray() As String
    Dim versionMajorNumber As Integer
    
    thisVersionStringArray = Split(versionString, ".")
    versionMajorNumber = checkNumeric(getAvailableElementString(thisVersionStringArray, 0))
    
    ' old copy: ActiveSoundEditor1, initalization in load
    
    
    Select Case componentIS
        Case "engine" '"adjmmseng.dll"
            If versionMajorNumber = 10 Then
                blnReturnValue = True
            End If
        Case "dj" '"amp3dj.ocx"
            If versionMajorNumber = 7 Then
                blnReturnValue = True
            End If
        Case "editor" '"asoedmms.ocx"
            If versionMajorNumber = 4 Then
                blnReturnValue = True
            End If
        Case "recorder" '"asrecmms.ocx"
            If versionMajorNumber = 6 Then
                blnReturnValue = True
            End If
    End Select
    
    If App.LogMode = 0 Then Debug.Print componentIS & ": " & versionString
    checkMMSVersion = blnReturnValue
    

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkMMSVersion: " & Err.Number & "  " & Err.Description)
End Function

Public Function getMMSVersionNotification() As String
On Error GoTo ErrorHandler
    
    Dim strReturn As String
        
    If defSelectedLanguageCode <> "hu" Then
        strReturn = "Invalid sound engine detected." & vbNewLine & _
                    "It is highly recommended to run" & vbNewLine & "recent ComponentRegister from 42NETMedia!"
    Else
        strReturn = "A munkaállomáson egy korábbi audio rendszert telepítettek!" & vbNewLine & "A program megfelelõ mûködése érdeképen" & vbNewLine & _
                    "javasoljuk a 42NETMedia által kiadott legfrissebb ComponentRegister futtatását."
    End If
    
    getMMSVersionNotification = strReturn
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getMMSVersionNotification: " & Err.Number & "  " & Err.Description)
End Function



Public Function GetShortDayName3Digits(selDate As String) As String
On Error Resume Next

    Dim dayNumber As Integer
    Dim myday As String
    
    dayNumber = Weekday(selDate, vbSunday)

    Select Case dayNumber
        Case 1
            myday = sysDay3Digits(1) '"VAS"
        Case 2
            myday = sysDay3Digits(2) '"HÉT"
        Case 3
            myday = sysDay3Digits(3) '"KED"
        Case 4
            myday = sysDay3Digits(4) '"SZE"
        Case 5
            myday = sysDay3Digits(5) '"CSÜ"
        Case 6
            myday = sysDay3Digits(6) '"PÉN"
        Case 7
            myday = sysDay3Digits(7) '"SZO"
    End Select
    GetShortDayName3Digits = myday
End Function



Public Function GetDay(ByVal dattime As Date)
    Dim myweekday As Integer, myday As String
    myweekday = Weekday(dattime, vbSunday)
    Select Case myweekday
        Case 1
            myday = sysDayNormal(1)
        Case 2
            myday = sysDayNormal(2)
        Case 3
            myday = sysDayNormal(3)
        Case 4
            myday = sysDayNormal(4)
        Case 5
            myday = sysDayNormal(5)
        Case 6
            myday = sysDayNormal(6)
        Case 7
            myday = sysDayNormal(7)
    End Select
    GetDay = myday
    
End Function

Public Function GetShortDayNameNormal(ByVal dayNumber As Integer)
    Dim myday As String
    Select Case dayNumber
        Case 1
            myday = sysDay1Digit(2) '"H"
        Case 2
            myday = sysDay1Digit(3) '"K"
        Case 3
            myday = sysDay1Digit(4) '"Sz"
        Case 4
            myday = sysDay1Digit(5) '"Cs"
        Case 5
            myday = sysDay1Digit(6) '"P"
        Case 6
            myday = sysDay1Digit(7) '"Sz"
        Case 7
            myday = sysDay1Digit(1) '"V"
    End Select
    GetShortDayNameNormal = myday
End Function

Public Function GetFileLength(pflDevice As Integer, selFile As String)
On Error GoTo ErrorHandler
    
    Dim infoHandle As Long
    
    Call BASS_SetDevice(pflDevice)
    
    infoHandle = BASS_StreamCreateFile(BASSFALSE, StrPtr(selFile), 0, 0, BASS_STREAM_AUTOFREE)
    
    GetFileLength = BASS_ChannelGetLength(infoHandle, BASS_POS_BYTE)
    
    Call BASS_StreamFree(infoHandle)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetFileLength: " & Err.Number & "  " & Err.Description)
End Function

'returns the time as a string, the time is in GMT.
Public Function getTheTime() As String
  GetSystemTime theTime
  getTheTime = theTime.wHour + theTime.wMinute + theTime.wSecond + theTime.wMilliseconds
End Function

Public Function getTheTimeMS() As Long
  GetSystemTime theTime
  getTheTimeMS = theTime.wMilliseconds
End Function

Public Function getTheTimeInMS() As Long
On Error Resume Next

  GetSystemTime theTime
  getTheTimeInMS = (((hour(Now) * 3600) + (Minute(Now) * 60) + Second(Now)) * 1000) + theTime.wMilliseconds
End Function

Public Function GetFormatedTimeWithMs() As String
On Error Resume Next
   
   GetSystemTime theTime2
   GetFormatedTimeWithMs = Now & "." & Format(theTime2.wMilliseconds, "000")

End Function

Public Function GetTimeOwnFormatted_DoubleForHugeLengths(ByVal length As Double) As String
On Error GoTo ErrorHandler
    
    Dim hrs As String
    Dim mins As String
    Dim secs As String
    
    hrs = Format(DateAdd("s", (length / 1000), "00"), "hh")
    mins = Format(DateAdd("s", (length / 1000), "00"), "nn")
    secs = Format(DateAdd("s", (length / 1000), "00"), "ss")
    
    GetTimeOwnFormatted_DoubleForHugeLengths = GetThisLangText(sysCaptions_common_expression(152), "" & hrs & "|" & mins & "|" & secs)
 
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetTimeOwnFormatted: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Function GetTimeOwnFormatted(ByVal length As Long) As String
On Error GoTo ErrorHandler
    
    Dim hrs As String
    Dim mins As String
    Dim secs As String
    
    hrs = Format(DateAdd("s", (length / 1000), "00"), "hh")
    mins = Format(DateAdd("s", (length / 1000), "00"), "nn")
    secs = Format(DateAdd("s", (length / 1000), "00"), "ss")
    
    GetTimeOwnFormatted = GetThisLangText(sysCaptions_common_expression(152), "" & hrs & "|" & mins & "|" & secs)
 
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetTimeOwnFormatted: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Function GetTimeOwnFormatted_ShorterDesc(ByVal length As Long) As String
On Error GoTo ErrorHandler
    
    Dim dispLength As String
    
    dispLength = Format(DateAdd("s", (length / 1000), "00"), "hh") & " h " & _
                Format(DateAdd("s", (length / 1000), "00"), "nn") & " m " & _
                Format(DateAdd("s", (length / 1000), "00"), "ss") & " s"
    
    GetTimeOwnFormatted_ShorterDesc = dispLength

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetTimeOwnFormatted_ShorterDesc: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function



Public Function setDblTime(dateText As String)
    setDblTime = Format(dateText, "yyyymmdd,hhmmss")
End Function

Public Function IsTime2(ByVal time As Variant) As Boolean
'*****************************************************************
'* This subroutine determines if a value is a valid time
'* (not  date).
'************************************************************
On Error Resume Next
  If IsDate(time) = True Then
    If CStr(time) Like "*#*.*#*" = False Then
      If Fix(CDate(time)) = 0 Then
        If CStr(time) Like "1[3-9]*[aApP]*" = False Then
          If CStr(time) Like "2[0-3]*[aApP]*" = False Then
            IsTime2 = True
          End If
        End If
      End If
    End If
  End If
  
End Function

''Returns - Total duration from seconds as Time format: HH:MM:SS
'Public Function GetTime(ByVal seconds As Double) As String
'    Dim hour As Single, min As Single, sec As Single
'    On Error Resume Next
'
'    hour = seconds / 60 / 60
'    sec = seconds Mod 60
'    min = (hour - Int(hour)) * 60
'
'    GetTime = Format(Int(hour), "00") & ":" & Format(Int(min), "00") & ":" & Format(Int(sec), "00")
'End Function

Public Function GetTimeWithHour(ByVal dSeconds As Double) As String
    On Error Resume Next
    GetTimeWithHour = Format(DateAdd("s", dSeconds, "0:00:00"), "hh:nn:ss")
End Function

Function GetTimeInSeconds(strTime As String) As Long
    On Error Resume Next
    strTime = Replace(strTime, "_", "0")
    Dim strDay As String: strDay = CInt(Left(strTime, 2)) + 1
    strDay = Format(strDay, "00")
    
    GetTimeInSeconds = DateDiff("s", DateSerial(1970, 1, 1), CDate("1970.01." & strDay & Right(strTime, 9)))
End Function


Public Function GetTimeWithDay(ByVal dSeconds As Double) As String
    On Error Resume Next
    Dim strDay As String: strDay = Format(DateAdd("s", dSeconds, "1970.01.01 00:00:00"), "dd")
    strDay = CInt(strDay) - 1
    strDay = Format(strDay, "00")
    
    GetTimeWithDay = strDay & ". " & Format(DateAdd("s", dSeconds, "1970.01.01 00:00:00"), "hh:mm:ss")
End Function

Public Function GetShortTime(ByVal dSeconds As Double) As String
    On Error Resume Next
    If dSeconds < 3600 Then
        GetShortTime = Format(DateAdd("s", dSeconds, "00:00"), "nn:ss")
    Else
        GetShortTime = Format(DateAdd("s", dSeconds, "0:00:00"), "h:nn:ss")
    End If
End Function

'Public Function GetShortTime2(ByVal seconds As Double) As String
'    Dim hour As Single, min As Single, sec As Single
'    On Error Resume Next
'
'    hour = Int(seconds / 60 / 60)
'    sec = seconds Mod 60
'    min = Int((hour - Int(hour)) * 60)
'
'    GetShortTime2 = Format(Int(min), "00") & ":" & Format(Int(sec), "00")
'End Function

Public Function GetShortMSTime(ByVal dSeconds As Double) As String
    Dim msTime As Long
    On Error Resume Next
    
    msTime = Int(dSeconds * 1000)
    GetShortMSTime = Format(DateAdd("s", dSeconds, "00:00"), "nn:ss") & "." & Format(Left$(Right$(msTime, 3), 3), "000")
End Function

Public Function GetTimeWithMS(ByVal dMiliSeconds As Long) As String
    On Error Resume Next
    
    GetTimeWithMS = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00:00"), "hh:nn:ss") & "." & Format(Right$(dMiliSeconds, 3), "000")
End Function

Public Function GetShortTimeWithMS(ByVal dMiliSeconds As Long) As String
    On Error Resume Next
    
    GetShortTimeWithMS = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00"), "nn:ss") & "." & Format(Right$(dMiliSeconds, 3), "000")
End Function

Public Function GetShortTimeWithShortMS(ByVal dMiliSeconds As Long) As String
    On Error Resume Next
    
    GetShortTimeWithShortMS = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00"), "nn:ss") & "." & Format(Left$(Right$(dMiliSeconds, 3), 1), "0")
End Function

Public Function GetShortMSTime2(ByVal dSeconds As Double) As String
    Dim msTime As Long
    On Error Resume Next
    
    msTime = Int(dSeconds * 1000)
    GetShortMSTime2 = Format(DateAdd("s", dSeconds, "00:00"), "nn:ss") & "." & Format(Left$(Right$(msTime, 3), 2), "00")
End Function

Public Function GetShortTimeFromMS(ByVal miliseconds As Long) As String
    Dim hour As Single, min As Single, ms As Single, sec As Single
    On Error Resume Next
    ms = miliseconds / 1000
    hour = ms / 3600
    min = Int((ms Mod 3600) / 60)
    sec = (ms Mod 3600) Mod 60
    GetShortTimeFromMS = Format(min, "00") & ":" & Format(ms, "00")
End Function

Public Function GetSecFromMS(ByVal miliseconds As Long) As String
    Dim hour As Single, min As Single, ms As Single, sec As Single
    On Error Resume Next
     ms = miliseconds / 1000
    GetSecFromMS = Int(ms)
End Function

Public Function GetJustMSTime(ByVal dSeconds As Double) As String
    Dim msTime As Long
    On Error Resume Next
    
    msTime = Int(dSeconds * 1000)
    GetJustMSTime = "." & Format(Left$(Right$(msTime, 3), 3), "000")
End Function

Public Function GetHours(ByVal seconds As Double) As String
    Dim hour As Single, min As Single, sec As Single
    On Error Resume Next

    hour = seconds / 60 / 60
    sec = seconds Mod 60
    min = (hour - Int(hour)) * 60

    GetHours = Format(Int(hour), "00")
End Function

Public Function GetMins(ByVal seconds As Double) As String
    Dim hour As Single, min As Single, sec As Single
    On Error Resume Next

    hour = seconds / 60 / 60
    sec = seconds Mod 60
    min = (hour - Int(hour)) * 60

    GetMins = Format(Int(min), "00")
End Function

Public Function GetSecs(ByVal seconds As Double) As String
    Dim hour As Single, min As Single, sec As Single
    On Error Resume Next

    hour = seconds / 60 / 60
    sec = seconds Mod 60
    min = (hour - Int(hour)) * 60

    GetSecs = Format(Int(sec), "00")
End Function

Public Function GetShortSecTime(ByVal seconds As Double) As String
    Dim hour As Single, min As Single, sec As Single
    On Error Resume Next
    
    hour = seconds / 60 / 60
    sec = seconds Mod 60
    min = (hour - Int(hour)) * 60

    GetShortSecTime = Format(Int(sec), "00")
End Function

Public Function SecondsToTime(ByVal dSeconds As Double) As String
    On Error Resume Next
    SecondsToTime = Format(DateAdd("s", dSeconds, "00:00:00"), "HH:mm:ss")
End Function

Public Function SecondsToShortTime(ByVal dSeconds As Double) As String
    On Error Resume Next
    SecondsToShortTime = Format(DateAdd("s", dSeconds, "00:00"), "nn:ss")
End Function

''''' Long
Public Function TimeToSeconds(ByVal dattime As String) As Long
    On Error Resume Next
    If Len(dattime) = 0 Then
        TimeToSeconds = 0
    Else: TimeToSeconds = (hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)
    End If
End Function

Public Function ShortTimeToSeconds(ByVal shortTime As String) As Long
   On Error Resume Next
   
'   If IsTime2(shortTime) = False Then
'        ShortTimeToSeconds = 0
'        Exit Function
'    End If
   
   If shortTime = "" Or shortTime = "__:__" Then
        ShortTimeToSeconds = 0
        Exit Function
    End If
   Dim dattime As Date
    dattime = "00:" & shortTime
    ShortTimeToSeconds = (hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)
End Function

Public Function ShortTimeToMS(ByVal shortTime As String) As Long
   On Error Resume Next
   
'   If IsTime2(shortTime) = False Then
'        ShortTimeToMS = 0
'        Exit Function
'    End If
   If shortTime = "" Or shortTime = "__:__" Then
        ShortTimeToMS = 0
        Exit Function
    End If
   Dim dattime As Date
    dattime = "00:" & shortTime
    
    
    ShortTimeToMS = ((hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)) * 1000
End Function


Public Function TimeToMS(ByVal dattime As String) As Long
    On Error Resume Next
    
    TimeToMS = (((hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)) * 1000)
End Function

Public Function TimeToMSNew(ByVal dattime As String) As Long
    On Error Resume Next
    
    Dim dtNormalDateTime As String
    Dim intMilliseconds As Integer
    dtNormalDateTime = Left$(dattime, 8)
    If Left(Right(dattime, 2), 1) = "." Then
    intMilliseconds = Right(dattime, 1) * 100
    End If
    
    TimeToMSNew = (((hour(dtNormalDateTime) * 3600) + (Minute(dtNormalDateTime) * 60) + Second(dtNormalDateTime)) * 1000) + intMilliseconds
End Function

Public Function IsTime(sTime As String) As Boolean
    On Error Resume Next
    
    If Left$(Trim$(sTime), 1) Like "#" Then
        IsTime = IsDate(Date & " " & sTime)
    End If
End Function

'Returns - Playing position in seconds of a stream (not for music)
Public Function GetPlayingPos(ByVal handle As Long) As Double
    On Error Resume Next
    GetPlayingPos = BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetPosition(handle, BASS_POS_BYTE))
End Function

'Returns - Total duration in seconds of stream/music
Public Function GetDuration(ByVal handle As Long) As Double
    On Error Resume Next
    GetDuration = BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetLength(handle, BASS_POS_BYTE))
End Function

Public Function GetMSDuration(ByVal handle As Long) As Long
    On Error Resume Next
    GetMSDuration = Round(1000 * BASS_ChannelBytes2Seconds(handle, BASS_ChannelGetLength(handle, BASS_POS_BYTE)))
End Function

Public Function GetSoundLength(FileName As String) As Double
    Dim TempStreamHandle As Long
    On Error Resume Next
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_AUTOFREE)
    GetSoundLength = GetDuration(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
End Function

Public Function GetSoundMSLength(FileName As String) As Long
    Dim TempStreamHandle As Long
    On Error Resume Next
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_DECODE)
    GetSoundMSLength = GetMSDuration(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
End Function

Public Function GetSoundMSLength2(FileName As String) As Long
    Dim TempStreamHandle As Long
    Dim TempMSLengths As Long
    
    On Error Resume Next
    
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_DECODE)
    TempMSLengths = GetMSDuration(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
    GetSoundMSLength2 = TempMSLengths
End Function

Public Function GetSoundMSLength3(FileName As String) As Long
    
    Dim TempStreamHandle As Long
    Dim TempMSLengths As Long
    
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_AUTOFREE)
    TempMSLengths = GetMSDuration(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
    
    GetSoundMSLength3 = TempMSLengths
    
End Function
    


Public Function GetMp3SoundLength(FileName As String) As Double
    Dim TempStreamHandle As Long
    On Error Resume Next
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_DECODE)
    GetMp3SoundLength = GetDuration(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
End Function

Public Function GetMp3SoundMSLength(FileName As String) As Long
    Dim TempStreamHandle As Long
    On Error Resume Next
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_DECODE)
    GetMp3SoundMSLength = GetMSDuration(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
End Function

Public Function GetSoundType(FileName As String) As String
    Dim TempStreamHandle As Long
    On Error Resume Next
    TempStreamHandle = BASS_StreamCreateFile(BASSFALSE, StrPtr(FileName), 0, 0, BASS_STREAM_DECODE)
    GetSoundType = GetType(TempStreamHandle)
    Call BASS_StreamFree(TempStreamHandle)
End Function

'Returns - 'Stereo'/'Mono' or 'MultiChannel'
Public Function GetMode(ByVal handle As Long) As String
    On Error Resume Next
    Call BASS_ChannelGetInfo(handle, info)
    Select Case info.chans
        Case 1: GetMode = "Mono"
        Case 2: GetMode = "Stereo"
        Case Else: GetMode = info.chans & " MultiChannel"
    End Select
End Function

'Returns - 8/16 bits
Public Function GetBits(ByVal handle As Long) As Byte
    On Error Resume Next
    Call BASS_ChannelGetInfo(handle, info)
    GetBits = IIf(info.flags And BASS_SAMPLE_8BITS, 8, 16)
End Function

'Returns - Sample Rate [Frequency]
Public Function GetFrequency(ByVal handle As Long) As Long
    On Error Resume Next
    Dim freq As Single
    Call BASS_ChannelGetAttribute(handle, BASS_ATTRIB_FREQ, freq)
    GetFrequency = CLng(freq)
End Function

'Returns - Kilo Bits Per Second
Public Function GetBitsPerSecond(ByVal handle As Long, ByVal FileLength As Long) As Long
    GetBitsPerSecond = CInt(((FileLength * 8) / GetDuration(handle)) / 1000)
End Function

'Returns - Type
Public Function GetType(ByVal handle As Long) As String
    On Error Resume Next
    Call BASS_ChannelGetInfo(handle, info)
    
    
    Select Case info.ctype
        Case BASS_CTYPE_STREAM_OGG
            GetType = "Ogg Vorbis"
        Case BASS_CTYPE_STREAM_MP1
            GetType = "MPEG layer 1"
        Case BASS_CTYPE_STREAM_MP2
            GetType = "MPEG layer 2"
        Case BASS_CTYPE_STREAM_MP3
            GetType = "MPEG layer 3"
        Case BASS_CTYPE_STREAM_AIFF
            GetType = "Audio IFF"
        Case BASS_CTYPE_STREAM_WAV_PCM
            GetType = "Windows PCM"
        Case BASS_CTYPE_STREAM_WAV_FLOAT
            GetType = "WAV FLOAT"
        Case BASS_CTYPE_STREAM_WAV
            GetType = "Stream Wave"
        'Case BASS_CHANNEL_STREAM_FLAC
            'GetType = "Free Lossless Audio Codec"
    End Select
End Function

Public Function GetSoundExtension(FileName As String) As String
On Error Resume Next

    Dim TempStreamHandle As Long
    Dim TempExtension As String
    
    TempStreamHandle = BASS_StreamCreateFile(False, StrPtr(FileName), 0, 0, BASS_STREAM_AUTOFREE)
    Call BASS_ChannelGetInfo(TempStreamHandle, info)
    
    Select Case info.ctype
        Case BASS_CTYPE_STREAM_OGG
            TempExtension = "ogg"
        Case BASS_CTYPE_STREAM_MP1
            TempExtension = "mp1"
        Case BASS_CTYPE_STREAM_MP2
            TempExtension = "mp2"
        Case BASS_CTYPE_STREAM_MP3
            TempExtension = "mp3"
        Case BASS_CTYPE_STREAM_AIFF
            TempExtension = "aif"
        Case BASS_CTYPE_STREAM_WAV_PCM
            TempExtension = "wav"
        Case BASS_CTYPE_STREAM_WAV_FLOAT
            TempExtension = "wav"
        Case BASS_CTYPE_STREAM_WAV
            TempExtension = "wav"
        'Case BASS_CHANNEL_STREAM_FLAC
            'TempExtension = "flac"
        Case Else
            TempExtension = "els"
    End Select
    
    Call BASS_StreamFree(TempStreamHandle)
    
    GetSoundExtension = TempExtension
End Function

Public Function GetBitrate(handle As Long)
    On Error Resume Next
    Dim length As Long, time As Long, floatposition As Long
    Dim tmpBitrate As Double
    
    length = BASS_StreamGetFilePosition(handle, BASS_FILEPOS_END)
    time = BASS_ChannelGetLength(handle, BASS_POS_BYTE)
    floatposition = BASS_ChannelBytes2Seconds(handle, time)
    
    tmpBitrate = (length / (125 * floatposition)) + 0.5
    
    If tmpBitrate > 340 Then
        GetBitrate = ""
    ElseIf Abs(tmpBitrate - 320) < 20 Then
        GetBitrate = ", 320 Kbps"
    ElseIf Abs(tmpBitrate - 256) < 20 Then
        GetBitrate = ", 256 Kbps"
    ElseIf Abs(tmpBitrate - 224) < 20 Then
        GetBitrate = ", 224 Kbps"
    ElseIf Abs(tmpBitrate - 192) < 20 Then
        GetBitrate = ", 192 Kbps"
    ElseIf Abs(tmpBitrate - 128) < 20 Then
        GetBitrate = ", 128 Kbps"
    ElseIf Abs(tmpBitrate - 112) < 16 Then
        GetBitrate = ", 112 Kbps"
    ElseIf Abs(tmpBitrate - 96) < 15 Then
        GetBitrate = ", 96 Kbps"
    ElseIf Abs(tmpBitrate - 80) < 15 Then
        GetBitrate = ", 80 Kbps"
    ElseIf Abs(tmpBitrate - 64) < 10 Then
        GetBitrate = ", 64 Kbps"
    ElseIf Abs(tmpBitrate - 56) < 10 Then
        GetBitrate = ", 56 Kbps"
    ElseIf Abs(tmpBitrate - 48) < 10 Then
        GetBitrate = ", 48 Kbps"
    ElseIf tmpBitrate < 40 Then
        GetBitrate = "< 40 Kbps"
    Else: GetBitrate = tmpBitrate
    End If
End Function
