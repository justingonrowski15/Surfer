Attribute VB_Name = "modCommon_Internationalisation_Reporter"
Option Explicit

Public sysCaption_reporter_custom_list_item(20) As String
Public sysTag_reporter_custom_list_item(21) As String
Public sysCaption_reporter_custom_list_display(20) As String

Public sysCaptions_reporter_expression(30) As String

Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageReporter_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageReporter_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageReporter_English()
On Error GoTo ErrorHandler

    '*******************************************************************************
    '*** INTERACTION warning english
    '*******************************************************************************
    
    '*******************************************************************************
    '*** quarter list custom settings English
    '*******************************************************************************
    sysCaption_reporter_custom_list_item(0) = ""
    sysCaption_reporter_custom_list_item(1) = "ID"
    sysCaption_reporter_custom_list_item(2) = "Performer"
    sysCaption_reporter_custom_list_item(3) = "Title"
    sysCaption_reporter_custom_list_item(4) = "Version"
    sysCaption_reporter_custom_list_item(5) = "Publisher"
    sysCaption_reporter_custom_list_item(6) = "Author"
    sysCaption_reporter_custom_list_item(7) = "Year"
    sysCaption_reporter_custom_list_item(8) = "Language"
    sysCaption_reporter_custom_list_item(9) = "Length"
    sysCaption_reporter_custom_list_item(10) = "PlayLength"
    sysCaption_reporter_custom_list_item(11) = "PlayDay"
    sysCaption_reporter_custom_list_item(12) = "PlayTime"
    sysCaption_reporter_custom_list_item(13) = "AirCode"
    
    sysCaption_reporter_custom_list_item(14) = "Style"
    sysCaption_reporter_custom_list_item(15) = "Album"
    sysCaption_reporter_custom_list_item(16) = "Origin"
    sysCaption_reporter_custom_list_item(17) = "EndOfPlayTime"
    sysCaption_reporter_custom_list_item(18) = ""
    sysCaption_reporter_custom_list_item(19) = ""
    sysCaption_reporter_custom_list_item(20) = ""
    
    sysTag_reporter_custom_list_item(0) = ""
    sysTag_reporter_custom_list_item(1) = "id"
    sysTag_reporter_custom_list_item(2) = "performer"
    sysTag_reporter_custom_list_item(3) = "title"
    sysTag_reporter_custom_list_item(4) = "version"
    sysTag_reporter_custom_list_item(5) = "publisher"
    sysTag_reporter_custom_list_item(6) = "author"
    sysTag_reporter_custom_list_item(7) = "year"
    sysTag_reporter_custom_list_item(8) = "language"
    sysTag_reporter_custom_list_item(9) = "length"
    sysTag_reporter_custom_list_item(10) = "playlength"
    sysTag_reporter_custom_list_item(11) = "playday"
    sysTag_reporter_custom_list_item(12) = "playTime"
    sysTag_reporter_custom_list_item(13) = "airCode"
    
    sysTag_reporter_custom_list_item(14) = "style"
    sysTag_reporter_custom_list_item(15) = "album"
    sysTag_reporter_custom_list_item(16) = "origin"
    sysTag_reporter_custom_list_item(17) = "endOfPlayTime"
    sysTag_reporter_custom_list_item(18) = "free1"
    sysTag_reporter_custom_list_item(19) = "free2"
    sysTag_reporter_custom_list_item(20) = "free3"
    
    sysCaption_reporter_custom_list_display(0) = "MUSIC"
    sysCaption_reporter_custom_list_display(1) = "Text files(*.txt)|*.txt"
    sysCaption_reporter_custom_list_display(2) = "Save playlist to file"
    
    sysCaption_reporter_custom_list_display(3) = "Upper case"
    sysCaption_reporter_custom_list_display(4) = "Foreign"
    sysCaption_reporter_custom_list_display(5) = "Domestic"
    

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageReporter_English: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageReporter_Hungarian()
On Error GoTo ErrorHandler

    '*******************************************************************************
    '*** INTERACTION warning hungarian
    '*******************************************************************************
     
    '*******************************************************************************
    '*** quarter list custom settings hungarian
    '*******************************************************************************
    sysCaption_reporter_custom_list_item(0) = ""
    sysCaption_reporter_custom_list_item(1) = "Azonosító"   'ID
    sysCaption_reporter_custom_list_item(2) = "Elõadó" '"Performer"
    sysCaption_reporter_custom_list_item(3) = "Mûcím (er.)" '"Title"
    sysCaption_reporter_custom_list_item(4) = "Mûcím (fo.)" '"Version"
    sysCaption_reporter_custom_list_item(5) = "Hangfelvételkiadó" '"Publisher"
    sysCaption_reporter_custom_list_item(6) = "Szerzõ" '"Author"
    sysCaption_reporter_custom_list_item(7) = "Év" '"Year"
    sysCaption_reporter_custom_list_item(8) = "Nyelv" '"Language"
    sysCaption_reporter_custom_list_item(9) = "Mûidõtartam" '"Length"
    sysCaption_reporter_custom_list_item(10) = "Felhasznált idõtarttam" '"PlayLength"
    sysCaption_reporter_custom_list_item(11) = "Felhasználás dátuma" '"PlayDay"
    sysCaption_reporter_custom_list_item(12) = "Felhasználás idõpontja" '"PlayTime"
    sysCaption_reporter_custom_list_item(13) = "Elhangzás jellemzõje" '"AirCode"
    
    sysCaption_reporter_custom_list_item(14) = "Stílus"
    sysCaption_reporter_custom_list_item(15) = "Album"
    sysCaption_reporter_custom_list_item(16) = "Származás"
    sysCaption_reporter_custom_list_item(17) = "Felvétel vége"
    sysCaption_reporter_custom_list_item(18) = ""
    sysCaption_reporter_custom_list_item(19) = ""
    sysCaption_reporter_custom_list_item(20) = ""
    
    sysTag_reporter_custom_list_item(0) = ""
    sysTag_reporter_custom_list_item(1) = "id"
    sysTag_reporter_custom_list_item(2) = "performer"
    sysTag_reporter_custom_list_item(3) = "title"
    sysTag_reporter_custom_list_item(4) = "version"
    sysTag_reporter_custom_list_item(5) = "publisher"
    sysTag_reporter_custom_list_item(6) = "author"
    sysTag_reporter_custom_list_item(7) = "year"
    sysTag_reporter_custom_list_item(8) = "language"
    sysTag_reporter_custom_list_item(9) = "length"
    sysTag_reporter_custom_list_item(10) = "playlength"
    sysTag_reporter_custom_list_item(11) = "playday"
    sysTag_reporter_custom_list_item(12) = "playTime"
    sysTag_reporter_custom_list_item(13) = "airCode"
    
    sysTag_reporter_custom_list_item(14) = "style"
    sysTag_reporter_custom_list_item(15) = "album"
    sysTag_reporter_custom_list_item(16) = "origin"
    sysTag_reporter_custom_list_item(17) = "endOfPlayTime"
    sysTag_reporter_custom_list_item(18) = "free1"
    sysTag_reporter_custom_list_item(19) = "free2"
    sysTag_reporter_custom_list_item(20) = "free3"
    
    sysCaption_reporter_custom_list_display(0) = "ZENE"
    sysCaption_reporter_custom_list_display(1) = "Szövegfájlok(*.txt)|*.txt"
    sysCaption_reporter_custom_list_display(2) = "Játszási lista mentése fájlba"
    
    sysCaption_reporter_custom_list_display(3) = "Nagy betûk"
    sysCaption_reporter_custom_list_display(4) = "Külföldi"
    sysCaption_reporter_custom_list_display(5) = "Hazai"
    
    
    sysCaptions_reporter_expression(1) = ""
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageReporter_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

