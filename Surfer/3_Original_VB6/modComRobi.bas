Attribute VB_Name = "modComRobi"
Option Explicit

''-------------------------
''some useful functions :)
''-------------------------
'' display error messages
'Public Sub Error_(ByVal es As String)
'    Call MsgBox(es & vbCrLf & "(error code: " & BASS_ErrorGetCode() & ")", vbExclamation, "Error")
'End Sub

'RPP = Return Proper Path
Function RPP(ByVal fp As String) As String
On Error GoTo ErrorHandler

    RPP = IIf(Mid(fp, Len(fp), 1) <> "\", fp & "\", fp)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "RPP: " & Err.Number & "  " & Err.Description)
End Function

' get file name from file path
Public Function GetFileName(ByVal fp As String) As String
On Error GoTo ErrorHandler

    GetFileName = Mid(fp, InStrRev(fp, "\") + 1)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetFileName: " & Err.Number & "  " & Err.Description)
End Function


Function getHexaPath(sId As Long) As String
    Dim hexNumber As String
    
    On Error Resume Next
    
    hexNumber = Hex(sId)
    
    If Len(hexNumber) = 1 Then getHexaPath = "00000000" & "\" & "0000000" & hexNumber
    If Len(hexNumber) = 2 Then getHexaPath = "00000000" & "\" & "000000" & hexNumber
    If Len(hexNumber) = 3 Then getHexaPath = "00000" & Left$(hexNumber, 1) & "00" & "\" & "00000" & hexNumber
    If Len(hexNumber) = 4 Then getHexaPath = "0000" & Left$(hexNumber, 2) & "00" & "\" & "0000" & hexNumber
    If Len(hexNumber) = 5 Then getHexaPath = "000" & Left$(hexNumber, 3) & "00" & "\" & "000" & hexNumber
End Function

Function get42SoundDir(flag As String, playID As Long) As String
On Error Resume Next

    Dim ID As String
    
    ID = Trim$(str(playID))
    
    Select Case Len(ID)
        Case 1
            get42SoundDir = flag & "0000000"
        Case 2
            get42SoundDir = flag & "0000000"
        Case 3
            get42SoundDir = flag & "0000" & Left$(ID, 1) & "00"
        Case 4
            get42SoundDir = flag & "000" & Left$(ID, 2) & "00"
        Case 5
            get42SoundDir = flag & "00" & Left$(ID, 3) & "00"
        Case 6
            get42SoundDir = flag & "0" & Left$(ID, 4) & "00"
        Case 7
            get42SoundDir = flag & Left$(ID, 5) & "0"
    End Select
End Function

Function get42SoundPath(flag As String, playID As Long) As String
On Error Resume Next
    
    Dim ID As String
    
    ID = Trim$(str(playID))
    
    Select Case Len(ID)
        Case 1
            get42SoundPath = flag & "0000000" & "\" & flag & "000000" & ID
        Case 2
            get42SoundPath = flag & "0000000" & "\" & flag & "00000" & ID
        Case 3
            get42SoundPath = flag & "0000" & Left$(ID, 1) & "00" & "\" & flag & "0000" & ID
        Case 4
            get42SoundPath = flag & "000" & Left$(ID, 2) & "00" & "\" & flag & "000" & ID
        Case 5
            get42SoundPath = flag & "00" & Left$(ID, 3) & "00" & "\" & flag & "00" & ID
        Case 6
            get42SoundPath = flag & "0" & Left$(ID, 4) & "00" & "\" & flag & "0" & ID
        Case 7
            get42SoundPath = flag & Left$(ID, 5) & "0" & "\" & flag & ID
    End Select
End Function

Function get42NewsThumbnailPath(flag As String, playID As Long) As String
On Error Resume Next
    
    Dim ID As String
    
    ID = Trim$(str(playID))
    
    Select Case Len(ID)
        Case 1
            get42NewsThumbnailPath = "N0000000" & "\" & "000000" & ID & flag
        Case 2
            get42NewsThumbnailPath = "N0000000" & "\" & "00000" & ID & flag
        Case 3
            get42NewsThumbnailPath = "N0000" & Left$(ID, 1) & "00" & "\" & "0000" & ID & flag
        Case 4
            get42NewsThumbnailPath = "N000" & Left$(ID, 2) & "00" & "\" & "000" & ID & flag
        Case 5
            get42NewsThumbnailPath = "N00" & Left$(ID, 3) & "00" & "\" & "00" & ID & flag
        Case 6
            get42NewsThumbnailPath = "N0" & Left$(ID, 4) & "00" & "\" & "0" & ID & flag
        Case 7
            get42NewsThumbnailPath = "N" & Left$(ID, 5) & "0" & "\" & ID & flag
    End Select
    
End Function

Public Function getTotalPathBySoundPath(flgItem As String, sndPath As String)
On Error Resume Next

    Select Case flgItem
        Case "D"
            getTotalPathBySoundPath = defSongPath & Trim(sndPath) & "." & defSongExt
        Case "S"
            getTotalPathBySoundPath = defSignalPath & Trim(sndPath) & "." & defSignalExt
        Case "R"
            getTotalPathBySoundPath = defCommercialPath & Trim(sndPath) & "." & defCommercialExt
        Case "V"
            getTotalPathBySoundPath = defVoicePath & Trim(sndPath) & "." & defVoiceExt
        Case "M"
            getTotalPathBySoundPath = defMp3Path & Trim(sndPath)
        Case "N"
            getTotalPathBySoundPath = defExtVoicePath & "\" & Trim(sndPath) & "." & defExtVoiceExt
    End Select
End Function




Public Function GetTotalPath(flgItem As String, playID As Long) As String
    Dim playFile As String
    
    On Error Resume Next
    
        Select Case flgItem
            Case "D"
                playFile = defSongPath & get42SoundPath(flgItem, playID) & "." & defSongExt
            Case "R"
                playFile = defCommercialPath & get42SoundPath(flgItem, playID) & "." & defCommercialExt
            Case "S"
                playFile = defSignalPath & get42SoundPath(flgItem, playID) & "." & defSignalExt
            Case "V"
                playFile = defVoicePath & get42SoundPath(flgItem, playID) & "." & defVoiceExt
            Case "T"
                playFile = defTeaserPath & get42SoundPath(flgItem, playID) & ".mp3"
            Case "N"
                playFile = defExtVoicePath & "\" & getHexaPath(playID) & "." & defExtVoiceExt
       End Select
  
    
    GetTotalPath = playFile
End Function

Public Function getTotalPathBySoundPath_Local(flgItem As String, sndPath As String) As String
On Error Resume Next
    
    Dim playFile As String
    
    If defEnableLocalPlay = 1 Then
        Select Case flgItem
            Case "D"
                playFile = defLocalPlayPath & "data-songs\" & Trim(sndPath) & "." & defSongExt
            Case "S"
                playFile = defLocalPlayPath & "data-jingles\" & Trim(sndPath) & "." & defSignalExt
            Case "R"
                playFile = defLocalPlayPath & "data-commercials\" & Trim(sndPath) & "." & defCommercialExt
            Case "V"
                playFile = defLocalPlayPath & "data-voice\" & Trim(sndPath) & "." & defVoiceExt
            Case "M"
                playFile = defLocalPlayPath & "data-mp3\" & Trim(sndPath)
        End Select

        If sFileExist(playFile) = True Then
            getTotalPathBySoundPath_Local = playFile
            Exit Function
        End If
    End If
    
    Select Case flgItem
        Case "D"
            playFile = defSongPath & Trim(sndPath) & "." & defSongExt
        Case "S"
            playFile = defSignalPath & Trim(sndPath) & "." & defSignalExt
        Case "R"
            playFile = defCommercialPath & Trim(sndPath) & "." & defCommercialExt
        Case "V"
            playFile = defVoicePath & Trim(sndPath) & "." & defVoiceExt
        Case "M"
            playFile = defMp3Path & Trim(sndPath)
    End Select
    
    getTotalPathBySoundPath_Local = playFile
    
End Function

Public Function GetTotalPath_Local(flgItem As String, playID As Long) As String
    
    Dim playFile As String
    
    On Error Resume Next
    
    If defEnableLocalPlay = 1 Then
        Select Case flgItem
             Case "D"
                 playFile = defLocalPlayPath & "data-songs\" & get42SoundPath(flgItem, playID) & "." & defSongExt
             Case "R"
                 playFile = defLocalPlayPath & "data-commercials\" & get42SoundPath(flgItem, playID) & "." & defCommercialExt
             Case "S"
                 playFile = defLocalPlayPath & "data-jingles\" & get42SoundPath(flgItem, playID) & "." & defSignalExt
             Case "V"
                 playFile = defLocalPlayPath & "data-voice\" & get42SoundPath(flgItem, playID) & "." & defVoiceExt
             Case "T"
                 playFile = defTeaserPath & get42SoundPath(flgItem, playID) & ".mp3"
        End Select
        
        If sFileExist(playFile) = True Then
            GetTotalPath_Local = playFile
            Exit Function
        End If
    End If
    
     Select Case flgItem
         Case "D"
             playFile = defSongPath & get42SoundPath(flgItem, playID) & "." & defSongExt
         Case "R"
             playFile = defCommercialPath & get42SoundPath(flgItem, playID) & "." & defCommercialExt
         Case "S"
             playFile = defSignalPath & get42SoundPath(flgItem, playID) & "." & defSignalExt
         Case "V"
             playFile = defVoicePath & get42SoundPath(flgItem, playID) & "." & defVoiceExt
         Case "T"
             playFile = defTeaserPath & get42SoundPath(flgItem, playID) & ".mp3"
    End Select
    
    GetTotalPath_Local = playFile
    
End Function

Public Function GetHexaTotalPath(flgItem As String, playID As Long) As String
    Dim playFile As String
    
    On Error Resume Next
    
        Select Case flgItem
'            Case "D"
'                PlayFile = defSongPath & "\" & getHexaPath(flgItem, playID) & "." & defSongExt
'            Case "R"
'                PlayFile = defCommercialPath & "\" & getHexaPath(flgItem, playID) & "." & defCommercialExt
'            Case "S"
'                PlayFile = defSignalPath & "\" & getHexaPath(flgItem, playID) & "." & defSignalExt
            Case "V"
                playFile = defExtVoicePath & "\" & getHexaPath(playID) & "." & defExtVoiceExt
       End Select
    
    GetHexaTotalPath = playFile
End Function

' this is used only in dropIns.... retrieve ID from soundpath (no ID data in dropins, only soundpath) ... for edit in Receditor
Public Function getIDFromSoundPath(flgItem As String, soundPath As String) As Long
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim extractedFile As String
        
    Select Case flgItem
        Case "D"
        
        Case "R"
        
        Case "S"
            extractedFile = ExtractFileName(soundPath)
            extractedFile = Replace$(extractedFile, "." & defSignalExt, "")
            extractedFile = Mid$(extractedFile, 2)  ' replace flag string ("V")
        Case "V"
            extractedFile = ExtractFileName(soundPath)
            extractedFile = Replace$(extractedFile, "." & defVoiceExt, "")
            extractedFile = Mid$(extractedFile, 2)  ' replace flag string ("V")
            
            soundID = checkLongNumeric(extractedFile)
    End Select
    
    getIDFromSoundPath = soundID
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getIDFromSoundPath: " & Err.Number & " " & Erl)
End Function

' match strings and put them in array
' MS VBScript Regular Expressions required
Public Function FindRegExp(myPattern As String, myString As String, replStart As String, replTerm As String) '' As RegExp
   'Create objects.
   Dim objRegExp As RegExp
   Dim objMatch As Match
   Dim colMatches   As MatchCollection
   Dim RetStr()
   Dim i As Integer
   
   On Error Resume Next

   ' Create a regular expression object.
   Set objRegExp = New RegExp

   'Set the pattern by using the Pattern property.
   objRegExp.pattern = myPattern

   ' Set Case Insensitivity.
   objRegExp.IgnoreCase = True

   'Set global applicability.
   objRegExp.Global = True

   'Test whether the String can be compared.
   If (objRegExp.Test(myString) = True) Then

        'Get the matches.
        Set colMatches = objRegExp.Execute(myString)   ' Execute search.

        For Each objMatch In colMatches   ' Iterate Matches collection.
            ReDim Preserve RetStr(i)
            RetStr(i) = Trim$(Replace(Replace(objMatch.value, replStart, ""), replTerm, ""))
            i = i + 1
        Next 'objMatch.Value
   Else
        ReDim Preserve RetStr(1)
        RetStr(0) = "NO"
   End If
   
   FindRegExp = RetStr
   
ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "FindRegExp: " & Err.Number & " " & Erl)
    Resume ExitFromFunction
End Function
