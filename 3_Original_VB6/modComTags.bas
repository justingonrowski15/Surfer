Attribute VB_Name = "modComTags"
Option Explicit
'///////////////////////////////////////////////////
'///Tag related functions, subs, and declarations///
'///////////////////////////////////////////////////
'/Declaration which enables tags.dll
'/Type designed to hold tag info from songs
Public Type SongTags
    strArtist     As String    '%ARTI
    strAlbum      As String    '%ALBM
    strTitle      As String    '%TITL
    strYear       As String    '%YEAR
    strTrack      As String    '%TRCK
    strGenre      As String    '%GNRE
    strComment    As String    '%CMNT
    strFormat     As String    'Format.. i.e. mp3, ogg, etc
    strFrequency  As String    'I.E. 44000khz, 48000khz, etc
    strBitrate    As String    'I.E. 128k, 192k, etc
    strComposer   As String    '%COMP
    strCopyright  As String    '%COPY
    strSubTitle As String      '%SUBT
    strDiscNr As String        '%DISC
    
End Type
Public Declare Function Read_tags Lib "tags.dll" Alias "TAGS_Read" (ByVal handle As Long, ByVal fmt As String) As Long
Public Declare Function Read_tags_error Lib "tags.dll" Alias "TAGS_GetLastErrorDesc" () As Long
Public Declare Function Read_tags_version Lib "tags.dll" Alias "TAGS_GetVersion" () As Long

'/Checks for errors which may have occured
Public Function GetTagReadError() As String

    'GetTagReadError = Read_tags_errors

End Function

'/Function Gets tags from specified Bass Stream
Public Function GetTags(StreamHandle As Long) As SongTags
On Error Resume Next

    With GetTags
        .strArtist = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%ARTI"))
        .strAlbum = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%ALBM"))
        .strTitle = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%TITL"))
        .strYear = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%YEAR"))
        .strTrack = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%TRCK"))
        .strGenre = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%GNRE"))
        .strComment = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%CMNT"))
        
        .strComposer = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%COMP"))
        .strCopyright = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%COPY"))
        .strSubTitle = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%SUBT"))
        .strDiscNr = VBStrFromAnsiPtr(Read_tags(StreamHandle, "%DISC"))
    End With

End Function

'/Function Gets tags from specified File (Assumes Bass is present)
Public Function GetTagsFromFile(ByVal PathToFile As String) As SongTags
On Error Resume Next

Dim StreamHold As Long

    StreamHold = BASS_StreamCreateFile(False, StrPtr(PathToFile), 0, 0, 0)
    With GetTagsFromFile
        .strArtist = VBStrFromAnsiPtr(Read_tags(StreamHold, "%ARTI"))
        .strAlbum = VBStrFromAnsiPtr(Read_tags(StreamHold, "%ALBM"))
        .strTitle = VBStrFromAnsiPtr(Read_tags(StreamHold, "%TITL"))
        .strYear = VBStrFromAnsiPtr(Read_tags(StreamHold, "%YEAR"))
        .strTrack = VBStrFromAnsiPtr(Read_tags(StreamHold, "%TRCK"))
        .strGenre = VBStrFromAnsiPtr(Read_tags(StreamHold, "%GNRE"))
        .strComment = VBStrFromAnsiPtr(Read_tags(StreamHold, "%CMNT"))
        
        .strComposer = VBStrFromAnsiPtr(Read_tags(StreamHold, "%COMP"))
        .strCopyright = VBStrFromAnsiPtr(Read_tags(StreamHold, "%COPY"))
        .strSubTitle = VBStrFromAnsiPtr(Read_tags(StreamHold, "%SUBT"))
        .strDiscNr = VBStrFromAnsiPtr(Read_tags(StreamHold, "%DISC"))
    End With 'GetTagsFromFile

End Function
