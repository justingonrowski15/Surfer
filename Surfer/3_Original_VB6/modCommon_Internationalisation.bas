Attribute VB_Name = "modCommon_Internationalisation"
Option Explicit

' interactions
Public sysCaptions_common_warning(50) As String
Public sysCaptions_common_question(50) As String
Public sysCaptions_common_expression(170) As String
Public sysCaptions_common_browser(60) As String

Public sysCaptions_common_dialog(20) As String

Public sysDayNormal(7) As String
Public sysDay3Digits(7) As String
Public sysDay1Digit(7) As String
Public sysTimeExpression(4) As String

Public probaCaptions(10) As String


Public Function getLoginDisplayText(Index As Integer) As String
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            getLoginDisplayText = defApplicationName & " betöltése..."
        Case Else
            getLoginDisplayText = "Initializing " & defApplicationName & "..."
    End Select
    
ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLoginDisplayText: " & Err.Number)
    Resume ExitFromFunction
End Function

Public Sub setLanguageCommon_English()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** days English
    '*******************************************************************************
    sysDayNormal(1) = "Sunday"
    sysDayNormal(2) = "Monday"
    sysDayNormal(3) = "Tuesday"
    sysDayNormal(4) = "Wednesday"
    sysDayNormal(5) = "Thursday"
    sysDayNormal(6) = "Friday"
    sysDayNormal(7) = "Saturday"
        
    sysDay3Digits(1) = "SUN"
    sysDay3Digits(2) = "MON"
    sysDay3Digits(3) = "TUE"
    sysDay3Digits(4) = "WED"
    sysDay3Digits(5) = "THU"
    sysDay3Digits(6) = "FRI"
    sysDay3Digits(7) = "SAT"
    
    sysDay1Digit(1) = "Su"
    sysDay1Digit(2) = "Mo"
    sysDay1Digit(3) = "Tu"
    sysDay1Digit(4) = "We"
    sysDay1Digit(5) = "Th"
    sysDay1Digit(6) = "Fr"
    sysDay1Digit(7) = "Sa"

    sysTimeExpression(0) = "seconds"
    sysTimeExpression(1) = "minutes"
    sysTimeExpression(2) = "hours"
    sysTimeExpression(3) = "hour"
    sysTimeExpression(4) = "hour"
    
   
    
  
    
    
    
    '*************************************************************************************************
    '*************************************************************************************************
    '*** browser
    '*************************************************************************************************
    '*************************************************************************************************
    
    sysCaptions_common_browser(0) = ""
    sysCaptions_common_browser(1) = "Performer"
    sysCaptions_common_browser(2) = "Title"
    sysCaptions_common_browser(3) = "Version"
    sysCaptions_common_browser(4) = "Info"
    sysCaptions_common_browser(5) = "Length"
    
    sysCaptions_common_browser(6) = "Time"
    sysCaptions_common_browser(7) = "Category"
    sysCaptions_common_browser(8) = "Style"
    sysCaptions_common_browser(9) = "Tempo"
    
    sysCaptions_common_browser(10) = "Language"
    sysCaptions_common_browser(11) = "Year"
    sysCaptions_common_browser(12) = "BPM"
    sysCaptions_common_browser(13) = "Fit"
    sysCaptions_common_browser(14) = "In list"
    sysCaptions_common_browser(15) = "Automatic selection"
    sysCaptions_common_browser(16) = "Folders"
    sysCaptions_common_browser(17) = "Jingle category"
    sysCaptions_common_browser(18) = "CLX category"
    sysCaptions_common_browser(19) = "Voice category"
    
    sysCaptions_common_browser(20) = "Title"
    sysCaptions_common_browser(21) = "Recorded"
    sysCaptions_common_browser(22) = "Jingle"
    sysCaptions_common_browser(23) = "Intro"
    sysCaptions_common_browser(24) = "Compilation"
    sysCaptions_common_browser(25) = "Date"
    sysCaptions_common_browser(26) = "Created"
    sysCaptions_common_browser(27) = "Modified"
    sysCaptions_common_browser(28) = "Data"
    sysCaptions_common_browser(29) = "Event"
    
    sysCaptions_common_browser(30) = "All stations"
    sysCaptions_common_browser(31) = "All songs"
    sysCaptions_common_browser(32) = "All jingles"
    sysCaptions_common_browser(33) = "All CLX"
    sysCaptions_common_browser(34) = "All voices"
    
    sysCaptions_common_browser(35) = "Not categorized"
    sysCaptions_common_browser(36) = "Not categorized songs"
    sysCaptions_common_browser(37) = "Not categorized jingles"
    sysCaptions_common_browser(38) = "Not categorized CLX"
    sysCaptions_common_browser(39) = "Not categorized voices"
    
    sysCaptions_common_browser(40) = "*A dal adatbázis üres"
    sysCaptions_common_browser(41) = "*A szignál adatbázis üres"
    sysCaptions_common_browser(42) = "*A clx adatbázis üres"
    sysCaptions_common_browser(43) = "*A voice adatbázis üres"
    sysCaptions_common_browser(44) = "Duration"
    
    
     
    '*******************************************************************************
    '*** INTERACTIONS warnings
    '*******************************************************************************
    sysCaptions_common_warning(0) = "No such user found!"
    sysCaptions_common_warning(1) = "Please check your username and password!"
    sysCaptions_common_warning(2) = "You may not have permission to use this program!"
    sysCaptions_common_warning(3) = "Please contact system administrator!"
    sysCaptions_common_warning(4) = "Can't find system file!"
    sysCaptions_common_warning(5) = "*Nem adott meg adatot!"
    sysCaptions_common_warning(6) = "This application is already running!"
    sysCaptions_common_warning(7) = "New version is now available!\nWe suggest you get the newest release!"
    sysCaptions_common_warning(8) = "No hardware key! Application will terminate!"
    sysCaptions_common_warning(9) = "Can't find system database!\nPlease check your network and database settings!"
    sysCaptions_common_warning(10) = "Can't find system directory!\nPlease check your network settings!\nApplication switches to local profile."
    sysCaptions_common_warning(11) = "Missing system DLL"
    sysCaptions_common_warning(12) = "Invalid system DLL"
    sysCaptions_common_warning(13) = "Can't find MusicScheduler system file!\nPlease contact system administrator!"
    
    sysCaptions_common_warning(14) = "Program can't start. Please check your regional settings!"
    sysCaptions_common_warning(15) = "Can't find log file!"
    
    sysCaptions_common_warning(16) = "Can't find 42net path in local!"
    sysCaptions_common_warning(17) = "Can't find 42net path on server!"
    sysCaptions_common_warning(18) = "Outdated application version!"
    
    sysCaptions_common_warning(19) = "Can't find"
    sysCaptions_common_warning(20) = ">> Corrupt file: "
    sysCaptions_common_warning(21) = "Please check soundcard settings in AdminTools!"
    sysCaptions_common_warning(22) = "PFL is disabled on this workstation!"
    sysCaptions_common_warning(23) = "Warning" 'Figyelmeztetés"
    sysCaptions_common_warning(24) = "You have no access to the data"
    sysCaptions_common_warning(25) = "Hiba történt az adatbázis lekérdezése során. Forduljon a rendszeradminisztrátorhoz!"
    
    sysCaptions_common_warning(26) = "Please fill required fields!"
    sysCaptions_common_warning(27) = "No match found"
    sysCaptions_common_warning(28) = "Cannot load file"
    sysCaptions_common_warning(29) = "Cannot export file"
    sysCaptions_common_warning(30) = "*Ezen a napon nincs elkészített mûsor"
    sysCaptions_common_warning(31) = "Can't play sound!"
    sysCaptions_common_warning(32) = "Can't initialize digital sound system!"
    sysCaptions_common_warning(33) = "*Nincs kapcsolat az adatbázissal!"
    sysCaptions_common_warning(34) = "*Nincs a feltételnek megfelelõ dal"
    sysCaptions_common_warning(35) = "*Nincs a feltételnek megfelelõ szignál"
    sysCaptions_common_warning(36) = "System dll for handling asio does not exists"
    sysCaptions_common_warning(37) = "Can't initialize ASIO sound system!"
    sysCaptions_common_warning(38) = "Can't initialize recording device!"
    sysCaptions_common_warning(39) = "Can't find folder!"
    sysCaptions_common_warning(40) = "*Hibásan megadott intervallum!"
    sysCaptions_common_warning(41) = "*A megadott elérési út nem található"
    sysCaptions_common_warning(42) = "Sorry, the license key has expired. Please contact your 42NET distributor!"
    sysCaptions_common_warning(43) = "The license key has expired"
    sysCaptions_common_warning(44) = "Please, select CLX category"
    
    sysCaptions_common_warning(45) = "Can't start play on soundcard"
    sysCaptions_common_warning(46) = "Can't change flow mode, because it's disabled in settings!"
    
    '*******************************************************************************
    '*** INTERACTION question
    '*******************************************************************************
    sysCaptions_common_question(1) = "Are you sure you want to exit?"
    sysCaptions_common_question(2) = "Would You like to delete?"
    sysCaptions_common_question(3) = "Are you sure you want to delete the selected item from playlist?"
    sysCaptions_common_question(4) = "Are you sure you want to delete the selected item from clx block?"
    sysCaptions_common_question(5) = "Would You like to delete selected playlist items?"
    
    '*******************************************************************************
    '*** INTERACTION expression
    '*******************************************************************************

    sysCaptions_common_expression(0) = "Day start"
    sysCaptions_common_expression(1) = ". clock start"
    sysCaptions_common_expression(2) = "Day end"
    sysCaptions_common_expression(3) = "song"
    sysCaptions_common_expression(4) = "none"
    sysCaptions_common_expression(5) = ". clock"
    
    sysCaptions_common_expression(6) = "<not defined>"
    
    sysCaptions_common_expression(7) = "Y"
    sysCaptions_common_expression(8) = "N"
    
    sysCaptions_common_expression(9) = "days"
    
    sysCaptions_common_expression(10) = "Yes"
    sysCaptions_common_expression(11) = "No"
    sysCaptions_common_expression(12) = "show"
    sysCaptions_common_expression(13) = "hide"
    sysCaptions_common_expression(14) = "error"
    sysCaptions_common_expression(15) = "Reserve songs"
    
    sysCaptions_common_expression(16) = "OK"
    sysCaptions_common_expression(17) = "CANCEL"
    sysCaptions_common_expression(18) = "DELETE"
    
    sysCaptions_common_expression(19) = "beginning"
    sysCaptions_common_expression(20) = "underlay"
    sysCaptions_common_expression(21) = "ending"
    sysCaptions_common_expression(22) = "breaking"
    
    sysCaptions_common_expression(24) = "Abbrev. (max 4)"
    sysCaptions_common_expression(25) = "Short info"
    sysCaptions_common_expression(26) = "Group %(var1)" '
    sysCaptions_common_expression(27) = "Type" '
    sysCaptions_common_expression(28) = "RDS text"
    
    sysCaptions_common_expression(30) = "Songs"
    sysCaptions_common_expression(31) = "Jingles"
    sysCaptions_common_expression(32) = "Wavs"
    sysCaptions_common_expression(33) = "CLX"
    sysCaptions_common_expression(34) = "Voice"
    sysCaptions_common_expression(35) = "Info"
    
    sysCaptions_common_expression(40) = "NAME:"
    sysCaptions_common_expression(41) = "PASSWORD:"
    sysCaptions_common_expression(42) = "Login"
    sysCaptions_common_expression(43) = "Cancel"
    
    sysCaptions_common_expression(44) = "Save"
    sysCaptions_common_expression(45) = "No"
    sysCaptions_common_expression(46) = "Play"
    sysCaptions_common_expression(47) = "Kilép"
    sysCaptions_common_expression(48) = "All"
    sysCaptions_common_expression(49) = "Clear"
    
    sysCaptions_common_expression(50) = "Commercials"
    sysCaptions_common_expression(51) = "Teaser"
    sysCaptions_common_expression(52) = "New"
    sysCaptions_common_expression(53) = "Short name"
    sysCaptions_common_expression(54) = "Logo"
    sysCaptions_common_expression(55) = "Default language"
    sysCaptions_common_expression(56) = "News"
    sysCaptions_common_expression(57) = "Playlist" '"Mûsorlista"
    sysCaptions_common_expression(58) = "Templates"
    sysCaptions_common_expression(59) = "Import"
    
    sysCaptions_common_expression(60) = "View"
    sysCaptions_common_expression(61) = "Windows"
    sysCaptions_common_expression(62) = "Karbantartás"
    sysCaptions_common_expression(63) = "Logs"
    sysCaptions_common_expression(64) = "SoundBrowser"
    sysCaptions_common_expression(65) = "FadeEditor"
    sysCaptions_common_expression(66) = "Jingle cart"
    sysCaptions_common_expression(67) = "Voice editor"
    sysCaptions_common_expression(68) = "Music structures"
    sysCaptions_common_expression(69) = "Orders"
    sysCaptions_common_expression(70) = "Sounds"
    sysCaptions_common_expression(71) = "MAM"
    sysCaptions_common_expression(72) = "View"
    sysCaptions_common_expression(73) = "offline"
    sysCaptions_common_expression(74) = "Exit"
    sysCaptions_common_expression(75) = "Refresh"
    sysCaptions_common_expression(76) = "Blocks"    ' simle clx
    sysCaptions_common_expression(77) = "Settings"
    sysCaptions_common_expression(78) = "Please select day"
    sysCaptions_common_expression(79) = "Please select radio"
    sysCaptions_common_expression(80) = "Export"
    sysCaptions_common_expression(81) = "Start"
    sysCaptions_common_expression(82) = "Stop"
    sysCaptions_common_expression(83) = "Copy"
    sysCaptions_common_expression(84) = "Paste"
    sysCaptions_common_expression(85) = "Test"
    sysCaptions_common_expression(86) = "Continue"
    sysCaptions_common_expression(87) = "Loading"
    sysCaptions_common_expression(88) = "Elõkészítés"
    sysCaptions_common_expression(89) = "Saving"
    sysCaptions_common_expression(90) = "Coping file"
    sysCaptions_common_expression(91) = "Generating peek file"
    sysCaptions_common_expression(92) = "Exporting"
    sysCaptions_common_expression(93) = "All clocks"
    sysCaptions_common_expression(94) = "Deselect all"
    sysCaptions_common_expression(95) = "Match"
    sysCaptions_common_expression(96) = "Color"
    sysCaptions_common_expression(97) = "Add new"
    
    sysCaptions_common_expression(98) = "Device"
    sysCaptions_common_expression(99) = "Input"
    sysCaptions_common_expression(100) = "Format"
    sysCaptions_common_expression(101) = "Interval"
    sysCaptions_common_expression(102) = "Recording"
    sysCaptions_common_expression(103) = "*Munkaállomás"
    sysCaptions_common_expression(104) = "Volume"
    sysCaptions_common_expression(105) = "*Felhasználó név"
    sysCaptions_common_expression(106) = "Application"
    sysCaptions_common_expression(107) = "Version"
    sysCaptions_common_expression(108) = "Event log"
    sysCaptions_common_expression(109) = "Active"
    sysCaptions_common_expression(110) = "Inactive"
    sysCaptions_common_expression(111) = "Copy"
    sysCaptions_common_expression(112) = "File info"
    sysCaptions_common_expression(113) = "Abort"
    sysCaptions_common_expression(114) = "Folder"
    sysCaptions_common_expression(115) = "Filter"
    sysCaptions_common_expression(116) = "Use filter"
    sysCaptions_common_expression(117) = "Order"
    
    sysCaptions_common_expression(120) = "character"
    sysCaptions_common_expression(121) = "Playlist info"
    sysCaptions_common_expression(122) = "Empty buffer"
    sysCaptions_common_expression(123) = "Record start"
    sysCaptions_common_expression(124) = "Record end"
    sysCaptions_common_expression(125) = "Serial Local start"
    sysCaptions_common_expression(126) = "Serial Local end"
    sysCaptions_common_expression(127) = "Playlist Local start (slave)"
    sysCaptions_common_expression(128) = "Playlist Local end (slave)"
    sysCaptions_common_expression(129) = "Wall Local start (slave)"
    
    sysCaptions_common_expression(130) = "Wall Local end (slave)"
    sysCaptions_common_expression(131) = "SwitchOut command"
    sysCaptions_common_expression(132) = "Copy to clipboard"
    sysCaptions_common_expression(133) = "Grouping"
    sysCaptions_common_expression(134) = "Playlist template"
    sysCaptions_common_expression(135) = "Total: %(var1)"
    sysCaptions_common_expression(136) = "Missing sounds"
    sysCaptions_common_expression(137) = "Stop"
    sysCaptions_common_expression(138) = "Check"
    sysCaptions_common_expression(139) = "Today"
    
    sysCaptions_common_expression(140) = "Soundcard"
    sysCaptions_common_expression(141) = "Layout"
    sysCaptions_common_expression(142) = "Enabled"
    sysCaptions_common_expression(143) = "On air window"
    sysCaptions_common_expression(144) = "Zone %(var1)"
    sysCaptions_common_expression(145) = "Ads template"
    sysCaptions_common_expression(146) = "Other settings"
    sysCaptions_common_expression(147) = "Command"
    sysCaptions_common_expression(148) = "Setting"
    sysCaptions_common_expression(149) = "Internet stream"
    sysCaptions_common_expression(150) = "Stream url"
    sysCaptions_common_expression(151) = "Missing"
    sysCaptions_common_expression(152) = "%(var1) hours %(var2) minutes %(var3) seconds"
    
    sysCaptions_common_expression(153) = "Tiltott felhasználó"
    sysCaptions_common_expression(154) = "Engedélyezett felhasználó"
    
    sysCaptions_common_expression(155) = "Csak a rádió saját kategóriái"
    sysCaptions_common_expression(156) = "%(var1) minutes"
    
    sysCaptions_common_expression(157) = "Not defined"
    sysCaptions_common_expression(158) = "Mûsorszám"
    sysCaptions_common_expression(159) = "TCR"
    sysCaptions_common_expression(160) = "Közérdekû közlemény"
    
    sysCaptions_common_expression(161) = "Licence remaining time"
    sysCaptions_common_expression(162) = "%(var1) years %(var2) months %(var3) days %(var4) hours %(var5) minutes"
    sysCaptions_common_expression(163) = "Licence"
    
    sysCaptions_common_expression(164) = "Block"
    sysCaptions_common_expression(165) = "%(var1) hours"
    
    sysCaptions_common_expression(166) = "Templates"
    sysCaptions_common_expression(167) = "copy of"
   
    
    sysCaptions_common_dialog(0) = "Format title" 'sysCaptions_editor_expression(34)
    sysCaptions_common_dialog(1) = "perf" 'sysCaptions_editor_expression(35)
    sysCaptions_common_dialog(2) = "title" 'sysCaptions_editor_expression(36)
    sysCaptions_common_dialog(3) = "version" 'sysCaptions_editor_expression(58)
    sysCaptions_common_dialog(4) = "extID" 'sysCaptions_editor_expression(59)
    sysCaptions_common_dialog(5) = "Sound"
    sysCaptions_common_dialog(6) = "All files" 'sysCaptions_editor_expression(57)
    
    sysCaptions_common_dialog(7) = "Select song" 'sysCaptions_editor_expression(54) = "
    sysCaptions_common_dialog(8) = "Select jingle" 'sysCaptions_editor_expression(55) = "
    sysCaptions_common_dialog(9) = "Select sound"
    sysCaptions_common_dialog(10) = "Text files"
    sysCaptions_common_dialog(11) = "Export sound"
    sysCaptions_common_dialog(12) = "*Válasszon mappát!"
    sysCaptions_common_dialog(13) = "Database"
    sysCaptions_common_dialog(14) = "Open database"
    sysCaptions_common_dialog(15) = "Load playlist"
    
    
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCommon_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCommon_Hungarian()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** days Hungarian
    '*******************************************************************************
    sysDayNormal(1) = "Vasárnap"
    sysDayNormal(2) = "Hétfõ"
    sysDayNormal(3) = "Kedd"
    sysDayNormal(4) = "Szerda"
    sysDayNormal(5) = "Csütörtök"
    sysDayNormal(6) = "Péntek"
    sysDayNormal(7) = "Szombat"
        
    sysDay3Digits(1) = "VAS"
    sysDay3Digits(2) = "HÉT"
    sysDay3Digits(3) = "KED"
    sysDay3Digits(4) = "SZE"
    sysDay3Digits(5) = "CSÜ"
    sysDay3Digits(6) = "PÉN"
    sysDay3Digits(7) = "SZO"
        
    
    sysDay1Digit(1) = "V"
    sysDay1Digit(2) = "H"
    sysDay1Digit(3) = "K"
    sysDay1Digit(4) = "Sz"
    sysDay1Digit(5) = "Cs"
    sysDay1Digit(6) = "P"
    sysDay1Digit(7) = "Sz"
    
    sysTimeExpression(0) = "másodperc"
    sysTimeExpression(1) = "perc"
    sysTimeExpression(2) = "óra"
    sysTimeExpression(3) = "óra"
    sysTimeExpression(4) = "órától"
    
    
    
    
    
    '*************************************************************************************************
    '*************************************************************************************************
    '*** browser
    '*************************************************************************************************
    '*************************************************************************************************
    
    sysCaptions_common_browser(0) = ""
    sysCaptions_common_browser(1) = "Elõadó"
    sysCaptions_common_browser(2) = "Dalcím"
    sysCaptions_common_browser(3) = "Verzió"
    sysCaptions_common_browser(4) = "Info"
    sysCaptions_common_browser(5) = "Hossz"
    
    sysCaptions_common_browser(6) = "Idõpont"
    sysCaptions_common_browser(7) = "Dal kategóriák"
    sysCaptions_common_browser(8) = "Stílus"
    sysCaptions_common_browser(9) = "Tempó"
    
    sysCaptions_common_browser(10) = "Nyelv"
    sysCaptions_common_browser(11) = "Év"
    sysCaptions_common_browser(12) = "BPM"
    sysCaptions_common_browser(13) = "Fit"
    sysCaptions_common_browser(14) = "Listában"
    sysCaptions_common_browser(15) = "Automatikus szerkesztésben"
    sysCaptions_common_browser(16) = "Mappák"
    sysCaptions_common_browser(17) = "Szignál kategóriák"
    sysCaptions_common_browser(18) = "CLX kategóriák"
    sysCaptions_common_browser(19) = "Voice kategóriák"
    
    sysCaptions_common_browser(20) = "Hanganyag"
    sysCaptions_common_browser(21) = "Felvéve"
    sysCaptions_common_browser(22) = "Szignál"
    sysCaptions_common_browser(23) = "Intro"
    sysCaptions_common_browser(24) = "Összeállítás"
    sysCaptions_common_browser(25) = "Dátum"
    sysCaptions_common_browser(26) = "Létrehozva"
    sysCaptions_common_browser(27) = "Módosítva"
    sysCaptions_common_browser(28) = "Adatok"
    
    sysCaptions_common_browser(29) = "Esemény"
    
    sysCaptions_common_browser(30) = "Minden rádióban"
    sysCaptions_common_browser(31) = "Minden dal"
    sysCaptions_common_browser(32) = "Minden szignál"
    sysCaptions_common_browser(33) = "Minden CLX"
    sysCaptions_common_browser(34) = "Minden voice"
    sysCaptions_common_browser(35) = "Nem kategorizált"
    
    sysCaptions_common_browser(36) = "Nem kategorizált dalok"
    sysCaptions_common_browser(37) = "Nem kategorizált szignálok"
    sysCaptions_common_browser(38) = "Nem kategorizált clx-k"
    sysCaptions_common_browser(39) = "Nem kategorizált voicek"
    
    sysCaptions_common_browser(40) = "A dal adatbázis üres"
    sysCaptions_common_browser(41) = "A szignál adatbázis üres"
    sysCaptions_common_browser(42) = "A clx adatbázis üres"
    sysCaptions_common_browser(43) = "A voice adatbázis üres"
    sysCaptions_common_browser(44) = "Idõtartam"
    

    
    '*******************************************************************************
    '*** INTERACTION warnings
    '*******************************************************************************
    sysCaptions_common_warning(0) = "A megadott felhasználónév vagy jelszó nem megfelelõ."
    sysCaptions_common_warning(1) = ""
    sysCaptions_common_warning(2) = "Nincs jogusultsága a program használatához!"
    sysCaptions_common_warning(3) = "Forduljon a rendszer-adminisztrátorhoz!"
    sysCaptions_common_warning(4) = "Nincs meg a rendszer inicializáló fájl!"
    sysCaptions_common_warning(5) = "Nem adott meg adatot!"
    sysCaptions_common_warning(6) = "Már fut a program!"
    sysCaptions_common_warning(7) = "A program új frissítése már elérhetõ!\nJavasoljuk, hogy töltse le az új verziót!"
    sysCaptions_common_warning(8) = "Nem találom a hardverkulcsot! A program leáll!"
    sysCaptions_common_warning(9) = "A rendszeradatbázis nem elérhetõ!\nEllenõrizze a hálózat és az adatbázis beállításait!"
    sysCaptions_common_warning(10) = "A rendszer mappa nem elérhetõ!\nEllenõrizze a hálózati beállításokat!\nA program átállt a helyi mappára"
    sysCaptions_common_warning(11) = "Hiányzik a rendszer DLL"
    sysCaptions_common_warning(12) = "Nem megfelelõ rendszer DLL"
    sysCaptions_common_warning(13) = "Nincs meg a MusicScheduler inicializáló fájl!\nForduljon a rendszeradminisztrátorhoz!"
    sysCaptions_common_warning(14) = "Program can't start. Please check your regional settings!"
    
    sysCaptions_common_warning(15) = "Can't find log file!"
    
    sysCaptions_common_warning(16) = "A 42net lokális mappa nem elérhetõ!" 'Can't find 42net path in local!"
    sysCaptions_common_warning(17) = "A 42net szerver mappa nem elérhetõ!"
    sysCaptions_common_warning(18) = "Nem megfelelõ program verzió!"
    
    sysCaptions_common_warning(19) = "Nem található: "
    sysCaptions_common_warning(20) = ">> Hibás fájl: "
    sysCaptions_common_warning(21) = "Ellenõrizze a hangkártya beállításokat az AdminTools programban!"
    sysCaptions_common_warning(22) = "A PFL nincs engedélyezve ezen a számítógépen!"
    sysCaptions_common_warning(23) = "Figyelmeztetés"
    sysCaptions_common_warning(24) = "Nincs hozzáférése az adatokhoz"
    
    sysCaptions_common_warning(25) = "Hiba történt az adatbázis lekérdezése során. Forduljon a rendszeradminisztrátorhoz!"
    sysCaptions_common_warning(26) = "Töltse ki az adatokat" 'Nincs találat"
    
    sysCaptions_common_warning(27) = "Nincs találat"
    sysCaptions_common_warning(28) = "Nem sikerült megnyitni a hanganyagot"
    sysCaptions_common_warning(29) = "Nem sikerült exportálni a hanganyagot"
    sysCaptions_common_warning(30) = "Ezen a napon nincs elkészített mûsor"
    sysCaptions_common_warning(31) = "A hanganyagot nem sikerül lejátszani!"
    sysCaptions_common_warning(32) = "Nem lehet inicializálini a hangkártyát!"
    sysCaptions_common_warning(33) = "Nincs kapcsolat az adatbázissal!"
    sysCaptions_common_warning(34) = "Nincs a feltételnek megfelelõ dal"
    sysCaptions_common_warning(35) = "Nincs a feltételnek megfelelõ szignál"
    sysCaptions_common_warning(36) = "Az ASIO rendszerfájl nem található!"
    sysCaptions_common_warning(37) = "Nem lehet inicializálini az ASIO-t!"
    sysCaptions_common_warning(38) = "Nem lehet inicializálini a felvevõ hangkártyát!"
    sysCaptions_common_warning(39) = "A mappa mem található!"
    sysCaptions_common_warning(40) = "Hibásan megadott intervallum!"
    sysCaptions_common_warning(41) = "A megadott elérési út nem található"
    sysCaptions_common_warning(42) = "Sajnálom, a licensz kulcs érvénytelen. Kérlek, fordulj a 42NET disztribútorhoz!"
    sysCaptions_common_warning(43) = "A licensz kulcs érvénytelen"
    sysCaptions_common_warning(44) = "Válasszon CLX kategóriát"
    sysCaptions_common_warning(45) = "Nem sikerül lejátszani a hanganyagot a hangeszközön"
    sysCaptions_common_warning(46) = "Nem lehet a tétel talpalásának státuszát nem tudod megváltoztatni, mert a funkció tiltva van!"
    
    
    '*******************************************************************************
    '*** INTERACTION question
    '*******************************************************************************
    sysCaptions_common_question(1) = "Kilép a programból?"
    sysCaptions_common_question(2) = "Törli?"
    sysCaptions_common_question(3) = "Biztos törli a mûsorlistából?"
    sysCaptions_common_question(4) = "Biztos törli a mûsorelemet a blokkból?"
    sysCaptions_common_question(5) = "Törli a kijelölt mûsorelemeket?"
    
    '*******************************************************************************
    '*** INTERACTION expression
    '*******************************************************************************

    sysCaptions_common_expression(0) = "Mûsor kezdés"
    sysCaptions_common_expression(1) = ". óra óraforduló"
    sysCaptions_common_expression(2) = "Mûsor vége"
    sysCaptions_common_expression(3) = "dal"
    sysCaptions_common_expression(4) = "üres"
    sysCaptions_common_expression(5) = ". óra"
    
    sysCaptions_common_expression(6) = "<nincs adat>"
    
    sysCaptions_common_expression(7) = "I"
    sysCaptions_common_expression(8) = "N"
    
    sysCaptions_common_expression(9) = "nap"
    
    sysCaptions_common_expression(10) = "Igen"
    sysCaptions_common_expression(11) = "Nem"
    sysCaptions_common_expression(12) = "Megjelenít"
    sysCaptions_common_expression(13) = "Eltüntet"
    sysCaptions_common_expression(14) = "Error"
    
    sysCaptions_common_expression(15) = "Tartalék dalok"
    
    sysCaptions_common_expression(16) = "OK"
    sysCaptions_common_expression(17) = "MÉGSEM"
    sysCaptions_common_expression(18) = "Törlés"
    
    sysCaptions_common_expression(19) = "kezdõ szignál"
    sysCaptions_common_expression(20) = "aláfestõ hanganyag"
    sysCaptions_common_expression(21) = "záró szignál"
    sysCaptions_common_expression(22) = "elválasztó szignál"
    
    sysCaptions_common_expression(24) = "Rövidítés (max 4)"
    sysCaptions_common_expression(25) = "Rövid infóban"
    sysCaptions_common_expression(26) = "%(var1). csoport"
    sysCaptions_common_expression(27) = "Típus" '
    sysCaptions_common_expression(28) = "RDS szöveg"
    
    sysCaptions_common_expression(30) = "Zenék"
    sysCaptions_common_expression(31) = "Szignálok"
    sysCaptions_common_expression(32) = "Wavok"
    sysCaptions_common_expression(33) = "CLX"
    sysCaptions_common_expression(34) = "Voice"
    sysCaptions_common_expression(35) = "Info"
    
    sysCaptions_common_expression(40) = "NÉV:"
    sysCaptions_common_expression(41) = "JELSZÓ:"
    sysCaptions_common_expression(42) = "Belépés"
    sysCaptions_common_expression(43) = "Mégsem"
    
    sysCaptions_common_expression(44) = "Mentés"
    sysCaptions_common_expression(45) = "Nem"
    sysCaptions_common_expression(46) = "Lejátszás"
    sysCaptions_common_expression(47) = "Kilép"
    sysCaptions_common_expression(48) = "Mind"
    sysCaptions_common_expression(49) = "Törlés"
    
    sysCaptions_common_expression(50) = "Reklámok"
    sysCaptions_common_expression(51) = "Teaserek"
    sysCaptions_common_expression(52) = "Új"
    sysCaptions_common_expression(53) = "Rövid név"
    sysCaptions_common_expression(54) = "Logo"
    sysCaptions_common_expression(55) = "Alapértelmezett nyelv"
    sysCaptions_common_expression(56) = "Hírek"
    sysCaptions_common_expression(57) = "Mûsorlista"
    sysCaptions_common_expression(58) = "Mûsorsablonok"
    sysCaptions_common_expression(59) = "Importálás"
    
    sysCaptions_common_expression(60) = "Nézet"
    sysCaptions_common_expression(61) = "Ablakok"
    sysCaptions_common_expression(62) = "Karbantartás"
    sysCaptions_common_expression(63) = "Naplók"
    
    sysCaptions_common_expression(64) = "SoundBrowser"
    
    sysCaptions_common_expression(65) = "FadeEditor"
    sysCaptions_common_expression(66) = "Jingle paletta"
    sysCaptions_common_expression(67) = "Voice editor"
    sysCaptions_common_expression(68) = "Zenei struktúrák"
    sysCaptions_common_expression(69) = "Megrendelések"
    sysCaptions_common_expression(70) = "Hanganyagok"
    sysCaptions_common_expression(71) = "MAM"
    sysCaptions_common_expression(72) = "Nézet"
    sysCaptions_common_expression(73) = "Kikapcsolva"
    sysCaptions_common_expression(74) = "Kilépés"
    sysCaptions_common_expression(75) = "Frissít"
    sysCaptions_common_expression(76) = "Blokkok"
    sysCaptions_common_expression(77) = "Beállítások"
    sysCaptions_common_expression(78) = "Válassza ki a dátumot"
    sysCaptions_common_expression(79) = "Válassza ki a rádiót"
    sysCaptions_common_expression(80) = "Exportálás"
    sysCaptions_common_expression(81) = "Indít"
    sysCaptions_common_expression(82) = "Stop"
    sysCaptions_common_expression(83) = "Másol"
    sysCaptions_common_expression(84) = "Beilleszt"
    sysCaptions_common_expression(85) = "Teszt"
    sysCaptions_common_expression(86) = "Folytat"
    sysCaptions_common_expression(87) = "Betöltés"
    sysCaptions_common_expression(88) = "Elõkészítés"
    sysCaptions_common_expression(89) = "Mentés"
    
    sysCaptions_common_expression(90) = "Hanganyag másolása"
    sysCaptions_common_expression(91) = "Peek fájl generálása"
    sysCaptions_common_expression(92) = "Exportálás"
    
    sysCaptions_common_expression(93) = "Minden óra"
    sysCaptions_common_expression(94) = "Törlés"
    sysCaptions_common_expression(95) = "Találat"
    sysCaptions_common_expression(96) = "Szín"
    sysCaptions_common_expression(97) = "Hozzáad"
    
   
    sysCaptions_common_expression(98) = "Eszköz" '"device"
    sysCaptions_common_expression(99) = "Bemenet" '  "input"
    sysCaptions_common_expression(100) = "Formátum" ' "format"
    sysCaptions_common_expression(101) = "Intervallum"
    sysCaptions_common_expression(102) = "Felvétel"
    sysCaptions_common_expression(103) = "Munkaállomás"
    sysCaptions_common_expression(104) = "Hangerõ"
    sysCaptions_common_expression(105) = "Felhasználó név"
    sysCaptions_common_expression(106) = "Alkalmazás"
    sysCaptions_common_expression(107) = "Verzió"   ' programverzió
    sysCaptions_common_expression(108) = "Napló"
    sysCaptions_common_expression(109) = "Aktív"
    sysCaptions_common_expression(110) = "Inaktív"
    sysCaptions_common_expression(111) = "Másolás"
    sysCaptions_common_expression(112) = "Fájl infó"
    sysCaptions_common_expression(113) = "Megszakítás"
    sysCaptions_common_expression(114) = "Mappa"
    sysCaptions_common_expression(115) = "Szûrõ"
    sysCaptions_common_expression(116) = "Szûrõ használata"
    sysCaptions_common_expression(117) = "Rendezés"
    
    sysCaptions_common_expression(120) = "karakter"
    sysCaptions_common_expression(121) = "Mûsorlista info"
    sysCaptions_common_expression(122) = "Üres hely"
    sysCaptions_common_expression(123) = "Record start"
    sysCaptions_common_expression(124) = "Record end"
    sysCaptions_common_expression(125) = "Soros Local start"
    sysCaptions_common_expression(126) = "Soros Local end"
    sysCaptions_common_expression(127) = "Playlist Local start (slave)"
    sysCaptions_common_expression(128) = "Playlist Local end (slave)"
    sysCaptions_common_expression(129) = "Wall Local start (slave)"
    
    sysCaptions_common_expression(130) = "Wall Local end (slave)"
    sysCaptions_common_expression(131) = "SwitchOut parancs"
    sysCaptions_common_expression(132) = "Másolás vágólapra"
    sysCaptions_common_expression(133) = "Csoportosítás"
    sysCaptions_common_expression(134) = "Mûsorsablon"
    sysCaptions_common_expression(135) = "Összesen: %(var1)"
    sysCaptions_common_expression(136) = "Hiányzó hanganyagok"
    sysCaptions_common_expression(137) = "Leállít"
    sysCaptions_common_expression(138) = "Ellenõrzés"
    sysCaptions_common_expression(139) = "Mai nap"
    
    sysCaptions_common_expression(140) = "Hangkártya"
    sysCaptions_common_expression(141) = "Elrendezés"
    sysCaptions_common_expression(142) = "Engedélyezve"
    sysCaptions_common_expression(143) = "On air ablak"
    sysCaptions_common_expression(144) = "%(var1). sáv"
    sysCaptions_common_expression(145) = "Reklám sablon"
    sysCaptions_common_expression(146) = "Egyéb beállítások"
    sysCaptions_common_expression(147) = "Parancs"
    sysCaptions_common_expression(148) = "Beállítás"
    
    sysCaptions_common_expression(149) = "Internetes stream"
    sysCaptions_common_expression(150) = "Stream url"
    sysCaptions_common_expression(151) = "Hiányzik"
    sysCaptions_common_expression(152) = "%(var1) óra %(var2) perc %(var3) másodperc"
    
    sysCaptions_common_expression(153) = "Tiltott felhasználó"
    sysCaptions_common_expression(154) = "Engedélyezett felhasználó"
    sysCaptions_common_expression(155) = "Csak a rádió saját kategóriái"
    
    sysCaptions_common_expression(156) = "%(var1) perc"
    
    sysCaptions_common_expression(157) = "Nincs definiálva"
    sysCaptions_common_expression(158) = "Mûsorszám"
    sysCaptions_common_expression(159) = "TCR"
    sysCaptions_common_expression(160) = "Közérdekû közlemény"
    
    sysCaptions_common_expression(161) = "Licensz hátralévõ idõ"
    sysCaptions_common_expression(162) = "%(var1) év %(var2) hónap %(var3) nap %(var4) óra %(var5) perc"
    sysCaptions_common_expression(163) = "Licensz"
    
    sysCaptions_common_expression(164) = "Blokk"
    
    sysCaptions_common_expression(165) = "%(var1) óra"
    sysCaptions_common_expression(166) = "Sablonok"
    sysCaptions_common_expression(167) = "másolat"
    
    sysCaptions_common_dialog(0) = "Fájlnév formázás" 'sysCaptions_editor_expression(34)
    sysCaptions_common_dialog(1) = "elõadó" 'sysCaptions_editor_expression(35)
    sysCaptions_common_dialog(2) = "cím" 'sysCaptions_editor_expression(36)
    sysCaptions_common_dialog(3) = "verzió" 'sysCaptions_editor_expression(58)
    sysCaptions_common_dialog(4) = "extID" 'sysCaptions_editor_expression(59)
    sysCaptions_common_dialog(5) = "Hanganyagok" '"Sound"
    sysCaptions_common_dialog(6) = "Minden file"
    sysCaptions_common_dialog(7) = "Dal kiválasztása" 'sysCaptions_editor_expression(54) = "
    sysCaptions_common_dialog(8) = "Szignál kiválasztása" 'sysCaptions_editor_expression(55) = "
    sysCaptions_common_dialog(9) = "Hanganyag kiválasztása"
    
    
    sysCaptions_common_dialog(10) = "Szövegfájlok"
    sysCaptions_common_dialog(11) = "Hanganyag exportálása"
    sysCaptions_common_dialog(12) = "Válasszon mappát!"
    sysCaptions_common_dialog(13) = "Adatbázis"
    sysCaptions_common_dialog(14) = "Adatbázis megnyitása"
    sysCaptions_common_dialog(15) = "Mûsor beolvasása"
    sysCaptions_common_dialog(16) = ""
    sysCaptions_common_dialog(17) = ""
    sysCaptions_common_dialog(18) = ""
    sysCaptions_common_dialog(19) = ""
       
    
    'sysCaptions_common_metadata(11) = "T"
    'sysCaptions_common_metadata(12) = "H"
    'sysCaptions_common_metadata(14) = "F"
 
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCommon_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Common()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisKey As String
    Dim thisID As Long
    
    If (Not xmlLanguageArray_ID) = True Then
    
    Else
        For i = LBound(xmlLanguageArray_ID) To UBound(xmlLanguageArray_ID)
            thisKey = Left$(xmlLanguageArray_ID(i), 7)
            thisID = checkNumeric(Mid$(xmlLanguageArray_ID(i), 9, 3))
            
            Select Case thisKey
                Case "com_wrn"
                    If thisID <= UBound(sysCaptions_common_warning) And Len(xmlLanguageArray_Text(i)) > 0 Then sysCaptions_common_warning(thisID) = xmlLanguageArray_Text(i)
                Case "com_qst"
                    If thisID <= UBound(sysCaptions_common_question) And Len(xmlLanguageArray_Text(i)) > 0 Then sysCaptions_common_question(thisID) = xmlLanguageArray_Text(i)
                Case "com_exp"
                    If thisID <= UBound(sysCaptions_common_expression) And Len(xmlLanguageArray_Text(i)) > 0 Then sysCaptions_common_expression(thisID) = xmlLanguageArray_Text(i)
                Case "com_bws"
                    If thisID <= UBound(sysCaptions_common_browser) And Len(xmlLanguageArray_Text(i)) > 0 Then sysCaptions_common_browser(thisID) = xmlLanguageArray_Text(i)

                Case "com_dia"
                    If thisID <= UBound(sysCaptions_common_dialog) And Len(xmlLanguageArray_Text(i)) > 0 Then sysCaptions_common_dialog(thisID) = xmlLanguageArray_Text(i)
                Case "com_dno"
                    If thisID <= UBound(sysDayNormal) And Len(xmlLanguageArray_Text(i)) > 0 Then sysDayNormal(thisID) = xmlLanguageArray_Text(i)
                Case "com_d3d"
                    If thisID <= UBound(sysDay3Digits) And Len(xmlLanguageArray_Text(i)) > 0 Then sysDay3Digits(thisID) = xmlLanguageArray_Text(i)
                Case "com_d1d"
                    If thisID <= UBound(sysDay1Digit) And Len(xmlLanguageArray_Text(i)) > 0 Then sysDay1Digit(thisID) = xmlLanguageArray_Text(i)
                Case "com_tim"
                    If thisID <= UBound(sysTimeExpression) And Len(xmlLanguageArray_Text(i)) > 0 Then sysTimeExpression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Common: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'***************************** new packages ***********************************************
'******************************************************************************************
'******************************************************************************************

'******************************************************************************************
' 2012.09.04
'******************************************************************************************
'    'english
'    "adm_lng" !!new class
'    sysCaptions_admintools_languages(1) = "Discovering available language packs" 'A rendelkezésre álló nyelvi csomagok ellenõrzése"
'    sysCaptions_admintools_languages(2) = "There are %(var1) language packs on host"
'    sysCaptions_admintools_languages(3) = "None language pack found on server at the moment"
'    sysCaptions_admintools_languages(4) = "*A nyelvi csomagok letöltése befejezõdött"
'    sysCaptions_admintools_languages(5) = "There are %(var1) language pack installed"
'    sysCaptions_admintools_languages(6) = "Downloading %(var1)"
'    sysCaptions_admintools_languages(7) = ""
'    sysCaptions_admintools_languages(8) = "An error occurred in communicating with the host, check the internet connection"
'    sysCaptions_admintools_languages(9) = "Can't find %(var1) pack on server"
'
'    sysCaptions_admintools_languages(10) = "%(var1) downloaded successfully"
'    sysCaptions_admintools_languages(11) = ""
'    sysCaptions_admintools_languages(12) = "" 'There are %(var1) language pack installed"
'    sysCaptions_admintools_languages(13) = "Connecting to the language host"
'    sysCaptions_admintools_languages(14) = "Successfully connected to the host"
'    sysCaptions_admintools_languages(15) = "Pack"
'
'    "com_exp"
'    sysCaptions_common_expression(139) = "Today"

'    sysCaptions_common_dialog(15)= "Load playlist"

'    sysCaptions_common_browser(0) = ""
'    sysCaptions_common_browser(1) = "Performer"
'    sysCaptions_common_browser(2) = "Title"
'    sysCaptions_common_browser(3) = "Version"
'    sysCaptions_common_browser(4) = "Info"
'    sysCaptions_common_browser(5) = "Length"
'
'    sysCaptions_common_browser(6) = "Time"
'    sysCaptions_common_browser(7) = "Category"
'    sysCaptions_common_browser(8) = "Style"
'    sysCaptions_common_browser(9) = "Tempo"
'
'    sysCaptions_common_browser(10) = "Language"
'    sysCaptions_common_browser(11) = "Year"
'    sysCaptions_common_browser(12) = "BPM"
'    sysCaptions_common_browser(13) = "Fit"
'    sysCaptions_common_browser(14) = "In list"
'    sysCaptions_common_browser(15) = "Automatic selection"
'    sysCaptions_common_browser(16) = "Folders"
'    sysCaptions_common_browser(17) = "Jingle category"
'    sysCaptions_common_browser(18) = "CLX category"
'    sysCaptions_common_browser(19) = "Voice category"
'
'    sysCaptions_common_browser(20) = "Title"
'    sysCaptions_common_browser(21) = "Recorded"
'    sysCaptions_common_browser(22) = "Jingle"
'    sysCaptions_common_browser(23) = "Intro"
'    sysCaptions_common_browser(24) = "Compilation"
'    sysCaptions_common_browser(25) = "Date"
'    sysCaptions_common_browser(26) = "Created"
'    sysCaptions_common_browser(27) = "Modified"
'    sysCaptions_common_browser(28) = "Data"
'    sysCaptions_common_browser(29) = "Event"
'
'    sysCaptions_common_browser(30) = "All stations"
'    sysCaptions_common_browser(31) = "All songs"
'    sysCaptions_common_browser(32) = "All jingles"
'    sysCaptions_common_browser(33) = "All CLX"
'    sysCaptions_common_browser(34) = "All voices"
'
'    sysCaptions_common_browser(35) = "Not categorized"
'    sysCaptions_common_browser(36) = "Not categorized songs"
'    sysCaptions_common_browser(37) = "Not categorized jingles"
'    sysCaptions_common_browser(38) = "Not categorized CLX"
'    sysCaptions_common_browser(39) = "Not categorized voices"
'
'    sysCaptions_common_browser(40) = "*A dal adatbázis üres"
'    sysCaptions_common_browser(41) = "*A szignál adatbázis üres"
'    sysCaptions_common_browser(42) = "*A clx adatbázis üres"
'    sysCaptions_common_browser(43) = "*A voice adatbázis üres"
'    sysCaptions_common_browser(44) = "Duration"
'
'    'hungarian
'    sysCaptions_admintools_languages(1) = "A rendelkezésre álló nyelvi csomagok ellenõrzése"
'    sysCaptions_admintools_languages(2) = "%(var1) nyelv csomag található"
'    sysCaptions_admintools_languages(3) = "Nincs letölthetõ nyelvi csomag"
'    sysCaptions_admintools_languages(4) = "A nyelvi csomagok letöltése befejezõdött"
'    sysCaptions_admintools_languages(5) = "Összesen %(var1) nyelvi csomagot telepítettünk"
'    sysCaptions_admintools_languages(6) = "Letöltés: %(var1)"
'    sysCaptions_admintools_languages(7) = ""
'    sysCaptions_admintools_languages(8) = "A csomag letöltése sikertelen, ellenõrizze az internetes csatlakozását"
'    sysCaptions_admintools_languages(9) = "A %(var1) csomag nem található a szerveren"
'
'    sysCaptions_admintools_languages(10) = "Sikeres letöltés: %(var1)"
'    sysCaptions_admintools_languages(11) = ""
'    sysCaptions_admintools_languages(12) = ""
'    sysCaptions_admintools_languages(13) = "Csatlakozás a kiszolgálóhoz"
'    sysCaptions_admintools_languages(14) = "Sikeres csatlakozás"
'    sysCaptions_admintools_languages(15) = "Csomag"
'
'    sysCaptions_common_expression(139) = "Mai nap"

'    sysCaptions_common_dialog(15)= "Mûsor beolvasása"
' "com_bws"
'    sysCaptions_common_browser(0) = ""
'    sysCaptions_common_browser(1) = "Elõadó"
'    sysCaptions_common_browser(2) = "Dalcím"
'    sysCaptions_common_browser(3) = "Verzió"
'    sysCaptions_common_browser(4) = "Info"
'    sysCaptions_common_browser(5) = "Hossz"
'
'    sysCaptions_common_browser(6) = "Idõpont"
'    sysCaptions_common_browser(7) = "Dal kategóriák"
'    sysCaptions_common_browser(8) = "Stílus"
'    sysCaptions_common_browser(9) = "Tempó"
'
'    sysCaptions_common_browser(10) = "Nyelv"
'    sysCaptions_common_browser(11) = "Év"
'    sysCaptions_common_browser(12) = "BPM"
'    sysCaptions_common_browser(13) = "Fit"
'    sysCaptions_common_browser(14) = "Listában"
'    sysCaptions_common_browser(15) = "Automatikus szerkesztésben"
'    sysCaptions_common_browser(16) = "Mappák"
'    sysCaptions_common_browser(17) = "Szignál kategóriák"
'    sysCaptions_common_browser(18) = "CLX kategóriák"
'    sysCaptions_common_browser(19) = "Voice kategóriák"
'
'    sysCaptions_common_browser(20) = "Hanganyag"
'    sysCaptions_common_browser(21) = "Felvéve"
'    sysCaptions_common_browser(22) = "Szignál"
'    sysCaptions_common_browser(23) = "Intro"
'    sysCaptions_common_browser(24) = "Összeállítás"
'    sysCaptions_common_browser(25) = "Dátum"
'    sysCaptions_common_browser(26) = "Létrehozva"
'    sysCaptions_common_browser(27) = "Módosítva"
'    sysCaptions_common_browser(28) = "Adatok"
'
'    sysCaptions_common_browser(29) = "Esemény"
'
'    sysCaptions_common_browser(30) = "Minden rádióban"
'    sysCaptions_common_browser(31) = "Minden dal"
'    sysCaptions_common_browser(32) = "Minden szignál"
'    sysCaptions_common_browser(33) = "Minden CLX"
'    sysCaptions_common_browser(34) = "Minden voice"
'    sysCaptions_common_browser(35) = "Nem kategorizált"
'
'    sysCaptions_common_browser(36) = "Nem kategorizált dalok"
'    sysCaptions_common_browser(37) = "Nem kategorizált szignálok"
'    sysCaptions_common_browser(38) = "Nem kategorizált clx-k"
'    sysCaptions_common_browser(39) = "Nem kategorizált voicek"
'
'    sysCaptions_common_browser(40) = "A dal adatbázis üres"
'    sysCaptions_common_browser(41) = "A szignál adatbázis üres"
'    sysCaptions_common_browser(42) = "A clx adatbázis üres"
'    sysCaptions_common_browser(43) = "A voice adatbázis üres"
'    sysCaptions_common_browser(44) = "Idõtartam"

'

'"adm_uac"
'    sysCaptions_admintools_uac(0) = "Felhasználói Hozzáférés Kezelés"
'    sysCaptions_admintools_uac(1) = "Felhasználók"
'    sysCaptions_admintools_uac(2) = "Felhasználó"
'    sysCaptions_admintools_uac(3) = "Felhasználói csoport"
'    sysCaptions_admintools_uac(4) = "Felhasználói csoportok"
'    sysCaptions_admintools_uac(5) = "Csoport"
'    sysCaptions_admintools_uac(6) = "Szûrési feltételek"
'    sysCaptions_admintools_uac(7) = "Vezetéknév"
'    sysCaptions_admintools_uac(8) = "Utónév"
'    sysCaptions_admintools_uac(9) = "Bejelentkezési név"
'
'    sysCaptions_admintools_uac(10) = "Beosztás"
'    sysCaptions_admintools_uac(11) = "Felelõs vezetõ"
'    sysCaptions_admintools_uac(12) = "Állomás"
'    sysCaptions_admintools_uac(13) = "Részleg"
'    sysCaptions_admintools_uac(14) = "Épület"
'    sysCaptions_admintools_uac(15) = "Emelet"
'    sysCaptions_admintools_uac(16) = "Ajtó"
'    sysCaptions_admintools_uac(17) = "Telefonszám"
'    sysCaptions_admintools_uac(18) = "Mellék"
'    sysCaptions_admintools_uac(19) = "Mobiltelefon"
'
'
'    sysCaptions_admintools_uac(20) = "Céges mobil"
'    sysCaptions_admintools_uac(21) = "Email"
'    sysCaptions_admintools_uac(22) = "Alap adatok"
'    sysCaptions_admintools_uac(23) = "Egyéb adatok"
'    sysCaptions_admintools_uac(24) = "Jogosultságok"
'    sysCaptions_admintools_uac(25) = "Felhasználó képe"
'    sysCaptions_admintools_uac(26) = "Kép hozzáadása"
'    sysCaptions_admintools_uac(27) = "Megjegyzés"
'    sysCaptions_admintools_uac(28) = "Jogosultság lejár"
'    sysCaptions_admintools_uac(29) = "Többszörös login engedélyezése"
'
'    sysCaptions_admintools_uac(30) = "Új felhasználó"
'    sysCaptions_admintools_uac(31) = "engedélyezett felhasználók: %(var1)\ntiltott felhasználók:  %(var2)"
'    sysCaptions_admintools_uac(32) = "Aktív felhasználók"
'    sysCaptions_admintools_uac(33) = "Ad import"
'    sysCaptions_admintools_uac(34) = "Státusz"
'    sysCaptions_admintools_uac(35) = "Jelszó"
'    sysCaptions_admintools_uac(36) = "Név"
'    sysCaptions_admintools_uac(37) = "A csoport tagjai"
'    sysCaptions_admintools_uac(38) = "Csoport"
'    sysCaptions_admintools_uac(39) = "Hitelesítés módja"
'
'    sysCaptions_admintools_uac(40) = "Hitelesítés Active Directory alapján"
'    sysCaptions_admintools_uac(41) = "Rádió hozzáférés"
'    sysCaptions_admintools_uac(42) = "Kategória adatok"
'    sysCaptions_admintools_uac(43) = "Modulok és funkciók"
'    sysCaptions_admintools_uac(44) = "Billentyûparancsok"
'    sysCaptions_admintools_uac(45) = "Program modulok"
'    sysCaptions_admintools_uac(46) = "Új csoport"
'    sysCaptions_admintools_uac(47) = ""
'    sysCaptions_admintools_uac(48) = ""
'    sysCaptions_admintools_uac(49) = ""
'
'    sysCaptions_admintools_uac(50) = "Feladat"
'    sysCaptions_admintools_uac(51) = "Dal kategóriák és hanganyagok"
'    sysCaptions_admintools_uac(52) = "Szignál kategóriák és hanganyagok"
'    sysCaptions_admintools_uac(53) = "CLX kategóriák és mûsorelemek"
'    sysCaptions_admintools_uac(54) = "Voice kategóriák és hanganyagok"
'    sysCaptions_admintools_uac(55) = "Hír csoportok és kategóriák"
'    sysCaptions_admintools_uac(56) = ""
'    sysCaptions_admintools_uac(57) = ""
'    sysCaptions_admintools_uac(58) = ""
'    sysCaptions_admintools_uac(59) = ""
'
'    sysCaptions_admintools_uac(60) = "LÁT"
'    sysCaptions_admintools_uac(61) = "MÓD"
'    sysCaptions_admintools_uac(62) = "ÚJ"
'    sysCaptions_admintools_uac(63) = "TÖR"
'    sysCaptions_admintools_uac(64) = "ADÁS"
'    sysCaptions_admintools_uac(65) = "Hozzáférés"
'    sysCaptions_admintools_uac(66) = "Funkció"
'    sysCaptions_admintools_uac(67) = ""
'    sysCaptions_admintools_uac(68) = ""
'    sysCaptions_admintools_uac(69) = ""
'
'    sysCaptions_admintools_uac(70) = "Jelszó megadása"
'    sysCaptions_admintools_uac(71) = "Jelszó csere"
'    sysCaptions_admintools_uac(72) = "Nem egyezik a két jelszó!"
'    sysCaptions_admintools_uac(73) = "A jelszó hossza %(var1) és %(var2) karakter között lehet!"
'    sysCaptions_admintools_uac(74) = "Jelszó újra"
'    sysCaptions_admintools_uac(75) = ""
'    sysCaptions_admintools_uac(76) = ""
'    sysCaptions_admintools_uac(77) = ""
'    sysCaptions_admintools_uac(78) = ""
'    sysCaptions_admintools_uac(79) = ""
'"adm_pla"
'sysCaptions_admintools_player(1) = "Szoftveres mixelés"
'    sysCaptions_admintools_player(2) = ""
'    sysCaptions_admintools_player(3) = "Elõadó/Dal figyelmeztetés"
'    sysCaptions_admintools_player(4) = "Playlist betûméret"
'    sysCaptions_admintools_player(5) = "2 sor"
'    sysCaptions_admintools_player(6) = "Multi playlist betûméret n/cs"
'
'    sysCaptions_admintools_player(7) = "Hangkártya beállítások (saját gép)"
'
'    sysCaptions_admintools_player(8) = "FaderStart aktív"
'    sysCaptions_admintools_player(9) = "Inverz parancsok"
'    sysCaptions_admintools_player(10) = "Közös beállítások"
'    sysCaptions_admintools_player(11) = "Átúsztatás"
'
'
'"adm_rep"
'sysCaptions_admintools_reporter(1) = "Playlist.hu beállítások"
'"adm_log"
'sysCaptions_admintools_log(1) = "Alap események"
'"adm_ver"
'sysCaptions_admintools_versions(1) = "számítógép törlése"
'    sysCaptions_admintools_versions(2) = "Törli a %(var1) számítógép verzió adatait?"

'******************************************************************************************
' 2012.09.13
'******************************************************************************************
'sysCaptions_common_metadata(276)="Last modified"
'sysCaptions_common_metadata(276)="Utolsó módosítás"
'sysCaptions_common_metadata(277) = "Interview"
'sysCaptions_common_metadata(277) = "Interjú"

'sysCaptions_common_expression(140) = "Soundcard"
'sysCaptions_common_expression(140) = "Hangkártya"
'sysCaptions_common_expression(141) = "Layout"
'sysCaptions_common_expression(141) = "Elrendezés"
'sysCaptions_common_expression(142) = "Enabled"
'sysCaptions_common_expression(142) = "Engedélyezve"
'sysCaptions_common_expression(143) = "On air window"
'sysCaptions_common_expression(143) = "On air ablak"
'sysCaptions_common_expression(144) = "Zone %(Var1)"
'sysCaptions_common_expression(144) = "%(Var1). sáv"
'sysCaptions_common_expression(145) = "Ads template"
'sysCaptions_common_expression(145) = "Reklám sablon"
'sysCaptions_common_expression(146) = "Other settings"
'sysCaptions_common_expression(146) = "Egyéb beállítások"
'sysCaptions_common_expression(147) = "Parancs"
'sysCaptions_common_expression(148) = "Setting"
'sysCaptions_common_expression(148) = "Beállítás"


'sysCaptions_admintools_commercials(0) = "Törli a reklámsáv beállítást?"
'sysCaptions_admintools_commercials(1) = "Menti a reklámsáv beállítást?"
'sysCaptions_admintools_commercials(2) = "Idõsávok"
'sysCaptions_admintools_commercials(3) = "Napi sablonok"
'sysCaptions_admintools_commercials(4) = "Fix mûsorelem"
'sysCaptions_admintools_commercials(5) = "Reklámblokkok szerkesztésének tiltása a Playerben"
'sysCaptions_admintools_commercials(6) = "Excell import"
'sysCaptions_admintools_commercials(7) = "Elérési utak (nem szerkeszthetõ)"
'sysCaptions_admintools_commercials(8) = "Tételek száma"
'sysCaptions_admintools_commercials(9) = "Listázás"
    
'sysCaptions_admintools_expression(30) = "Font size"
'sysCaptions_admintools_expression(30) = "Betûméret"
'sysCaptions_admintools_expression(31) = "This computer"
'sysCaptions_admintools_expression(31) = "Ez a számítógép"
'sysCaptions_admintools_expression(32) = "*A beállítások hiányzanak"
'sysCaptions_admintools_expression(32) = "A beállítások hiányzanak"
'sysCaptions_admintools_expression(33) = "Common settings"
'sysCaptions_admintools_expression(33) = "Közös beállítások"
'sysCaptions_admintools_expression(34) = "Font type"
'sysCaptions_admintools_expression(34) = "Betûtípus"

'sysCaptions_admintools_news(1) = "A helyesírás-ellenõrzés megtörtént."
'sysCaptions_admintools_news(2) = "Nincs telepített szövegszerkesztõ!"
'sysCaptions_admintools_news(3) = "Hírcsoportok és kategóriák"
'sysCaptions_admintools_news(4) = "Hírcsoport beállítások"
'sysCaptions_admintools_news(5) = "Hírcsoport"
'sysCaptions_admintools_news(6) = "Elõtag"
'sysCaptions_admintools_news(7) = "Reklámblokkokat nem szerkeszthet a 42news programban, válasszon másik clx kategóriát!"
'sysCaptions_admintools_news(8) = "Nevezze el a hírcsoportot!"
'sysCaptions_admintools_news(9) = "Adja meg a használt clx kategóriát!"
'sysCaptions_admintools_news(10) = "Adjon meg voice kategóriát a hírek hanganyagainak!"
'sysCaptions_admintools_news(11) = "Adjon meg voice kategóriát az interjúknak!"
'sysCaptions_admintools_news(12) = "Adjon meg voice kategóriát a hírek hanganyagainak vagy válassza az automatikus voice csoport készítést!"
'sysCaptions_admintools_news(13) = "Adjon meg voice kategóriát az interjúknak vagy válassza az automatikus voice csoport készítést!"
'sysCaptions_admintools_news(14) = "Nevezze el a kategóriát!"
'sysCaptions_admintools_news(15) = "Voice csoport automatikus készítése"
'sysCaptions_admintools_news(16) = "Kategória beállítások"
'sysCaptions_admintools_news(17) = "Hír kategória"
'sysCaptions_admintools_news(18) = "Külsõ hírforrás"
'sysCaptions_admintools_news(19) = "Hírolvasók"
'
'sysCaptions_admintools_news(20) = "Alapértelmezett érvényességi idõ"
'sysCaptions_admintools_news(21) = "Sorszám a hírblokkban"
'sysCaptions_admintools_news(22) = "Felvétel engedélyezve"
'sysCaptions_admintools_news(23) = "Felvétel tiltása"
'sysCaptions_admintools_news(24) = "Hírlista  beállítások"
'sysCaptions_admintools_news(25) = "Sorszám a hírlistában"
'sysCaptions_admintools_news(26) = "Hír szerkesztés beállítások"
'sysCaptions_admintools_news(27) = "Interjú másolat"
'sysCaptions_admintools_news(28) = "Hírblokk beállítások"
'sysCaptions_admintools_news(29) = "Headline kizárólagos használata"
'
'sysCaptions_admintools_news(30) = "%(var1) nap"
'sysCaptions_admintools_news(31) = "%(var1) hét"
'sysCaptions_admintools_news(32) = "%(var1) hónap"



'"adm_srf"
'sysCaptions_admintools_surfer(1) ="*Surfer CartsWall beállítások (saját)"
'sysCaptions_admintools_surfer(1) ="Surfer CartsWall beállítások (saját)"
'sysCaptions_admintools_surfer(2) ="*CartsWall 1/2 beállítások (saját)"
'sysCaptions_admintools_surfer(2) ="CartsWall 1/2 beállítások (saját)"
'sysCaptions_admintools_surfer(3) = "Items"
'sysCaptions_admintools_surfer(3) = "Elemek"
'sysCaptions_admintools_surfer(4) = "*Keresési találatok megjelenítése a browser ablakban"
'sysCaptions_admintools_surfer(4) = "*Keresési találatok megjelenítése a browser ablakban"
'sysCaptions_admintools_surfer(5) = "*Sound Browser (közös beállítás)"
'sysCaptions_admintools_surfer(5) = "Sound Browser (közös beállítás)"


'"adm_rec"
'sysCaptions_admintools_recorder(1) = "*Hangkártya beállítások (saját gép)"
'sysCaptions_admintools_recorder(2) = "*Felvétenél figyelmeztés ha nincs elmentve"
'sysCaptions_admintools_recorder(3) = "*Biztonsági másolat készítése"
'sysCaptions_admintools_recorder(4) = "Blue"
'sysCaptions_admintools_recorder(5) = "Orange"
'sysCaptions_admintools_recorder(6) = "Waveform color"
'
'sysCaptions_admintools_recorder(1) = "Hangkártya beállítások (saját gép)"
'sysCaptions_admintools_recorder(2) = "Felvétenél figyelmeztés ha nincs elmentve"
'sysCaptions_admintools_recorder(3) = "Biztonsági másolat készítése"
'sysCaptions_admintools_recorder(4) = "Kék"
'sysCaptions_admintools_recorder(5) = "Narancssárga"
'sysCaptions_admintools_recorder(6) = "Hullámforma színe"

'"adm_swi"
'sysCaptions_admintools_switchout(1) = "Közös beállítások"
'sysCaptions_admintools_switchout(2) = "Lekapcsolások idõzítése"
'sysCaptions_admintools_switchout(3) = "Player beállítások (saját gép)"
'sysCaptions_admintools_switchout(4) = "Ez a rádió használja a SwitchOut-ot"
'sysCaptions_admintools_switchout(5) = "Lejátszó"
'sysCaptions_admintools_switchout(6) = "Slave számítógép"
'sysCaptions_admintools_switchout(7) = "Slave port"
'sysCaptions_admintools_switchout(8) = ""
'
'sysCaptions_admintools_switchout(9) = "Lekapcsolás engedélyezve"
'sysCaptions_admintools_switchout(10) = "Player számítógép"
'sysCaptions_admintools_switchout(11) = "Player port"
'sysCaptions_admintools_switchout(12) = "Lekapcsolások a táblázat alapján"
'sysCaptions_admintools_switchout(13) = "Idõzítõ aktiválása"
'sysCaptions_admintools_switchout(14) = "Player indítása helyi kapcsolásnál"
'sysCaptions_admintools_switchout(15) = "Player stop külsõ kapcsolásnál"
'sysCaptions_admintools_switchout(16) = "Local/external megnevezések"
'sysCaptions_admintools_switchout(17) = "Switch fade in/out idõ"
'sysCaptions_admintools_switchout(18) = "Soros port"
'sysCaptions_admintools_switchout(19) = "Vezérlõ sztring"
'sysCaptions_admintools_switchout(20) = "Hangkártya beállítások (csak saját gépen)"
'sysCaptions_admintools_switchout(21) = "Bemenet ID"
'sysCaptions_admintools_switchout(22) = "player socket figyelés"

'"adm_rds"
'sysCaptions_admintools_rds(1) = "PIRA beállítások"
'sysCaptions_admintools_rds(2) = "Port áthidalása"
'sysCaptions_admintools_rds(3) = "Alapértelmezett szöveg"
'sysCaptions_admintools_rds(4) = "WAV fájloknál alapértelmezett szöveg"

'"adm_nme"
'sysCaptions_admintools_newmedia(1) = ""
'sysCaptions_admintools_newmedia(2) = "Aktiválás"
'sysCaptions_admintools_newmedia(3) = "Képújság"
'sysCaptions_admintools_newmedia(4) = ""
'sysCaptions_admintools_newmedia(5) = "FTP"
'sysCaptions_admintools_newmedia(6) = "MySQL"
'sysCaptions_admintools_newmedia(7) = "MySQL táblák"
'sysCaptions_admintools_newmedia(8) = ""
'sysCaptions_admintools_newmedia(9) = ""
'
'sysCaptions_admintools_newmedia(10) = "OnAir XML"
'sysCaptions_admintools_newmedia(11) = "News XML"
'sysCaptions_admintools_newmedia(12) = "Képújság mappa"
'sysCaptions_admintools_newmedia(13) = "Hír kategóriák: képújság"
'sysCaptions_admintools_newmedia(14) = "Nem szerepel a listában"
'sysCaptions_admintools_newmedia(15) = "Utolsó %(var1) hír"
'sysCaptions_admintools_newmedia(16) = ""
'sysCaptions_admintools_newmedia(17) = ""
'sysCaptions_admintools_newmedia(18) = ""
'sysCaptions_admintools_newmedia(19) = ""
'
'sysCaptions_admintools_newmedia(20) = "FTP beállítások"
'sysCaptions_admintools_newmedia(21) = "FTP könyvtár beállítások"
'sysCaptions_admintools_newmedia(22) = "news képek"
'sysCaptions_admintools_newmedia(23) = "news miniatûrök"
'sysCaptions_admintools_newmedia(24) = "hírek XML"
'sysCaptions_admintools_newmedia(25) = "onair XML"
'sysCaptions_admintools_newmedia(26) = "onair XML típus"
'sysCaptions_admintools_newmedia(27) = "mûsorok"
'sysCaptions_admintools_newmedia(28) = "mûsorvezetõk"
'sysCaptions_admintools_newmedia(29) = "elõadói képek"
'sysCaptions_admintools_newmedia(30) = "%(var1) másodperc"
'sysCaptions_admintools_newmedia(31) = "%(var1) perc"
'sysCaptions_admintools_newmedia(32) = "%(var1) óra"



'******************************************************************************************
' 2012.09.15
'******************************************************************************************

'sysCaptions_commercials_warning(49) = "Hanganyag hozzáadása folyamatban"
'sysCaptions_commercials_warning(50) = "A kampány kezdõ dátum nem lehet a mainál korábbi idõpont!"
'sysCaptions_commercials_warning(51) = "Futó kampány kezdõ dátum nem módosítható!"
'sysCaptions_commercials_warning(52) = "A kampány kezdõ dátum nem lehet a mainál korábbi idõpont!"
'sysCaptions_commercials_warning(53) = "A kampány vége dátum nem lehet a mainál korábbi idõpont!"
'sysCaptions_commercials_warning(54) = "A kampány vége %(var1) nem elõzheti meg a kampány kezdetét! %(var2)"
'sysCaptions_commercials_warning(55) = "Megváltozott a kampány intervalluma, a program módosította a hanganyag intervallumokat.\nMentse el ismét a megrendelést!"
'sysCaptions_commercials_warning(56) = "A kampány %(var1) és %(var2) között érvényes,\nezért nem diszponálható a %(var3) napon!"

'sysCaptions_newmedia_log(40) = "XML diszpók készítése ORM részére"
'sysCaptions_newmedia_log(41) = "összesen %(var1) új XML diszpó létrehozva"
'sysCaptions_newmedia_log(42) = "ORM XML diszpók feltöltése"
'sysCaptions_newmedia_log(43) = "nincs új ORM XML diszpó"
'sysCaptions_newmedia_log(44) = "%(var1) készítése"
'sysCaptions_newmedia_log(45) = "manuális XML diszpók készítése ORM részére"
'sysCaptions_newmedia_log(46) = "könyvtár létrehozása"


'sysCaptions_multi_expression (1)="Minden rádió"


'sysCaptions_common_expression(149) = "Internetes stream"
'sysCaptions_common_expression(150) = "Stream url"
'sysCaptions_common_expression(151) = "Hiányzik"
'sysCaptions_common_expression(152)= "%(var1) óra %(var2) perc %(var3) másodperc"
'sysCaptions_common_expression(153) = "Tiltott felhasználó"
'sysCaptions_common_expression(154) = "Engedélyezett felhasználó"
'sysCaptions_common_expression(155) = "Csak a rádió saját kategóriái"
'sysCaptions_common_expression(156) = "%(var1) perc"

'sysCaptions_common_expression(157) = "Nincs definiálva"
'sysCaptions_common_expression(158) = "Mûsorszám"
'sysCaptions_common_expression(159) = "TCR"
'sysCaptions_common_expression(160) = "Közérdekû közlemény"

'sysCaptions_common_expression(161) = "Licensz hátralévõ idõ"
'sysCaptions_common_expression(162) = "%(var1) év %(var2) hónap %(var3) nap %(var4) óra %(var5) perc"
'sysCaptions_common_expression(163) = "Licensz"

'sysCaptions_editor_templatesettings(15) = "Dalok elõször"
'sysCaptions_editor_templatesettings(16) = "Szignálok elõször"
    
'sysCaptions_editor_templatesettings(18) = "Dalok és szignálok"
'sysCaptions_editor_templatesettings(19) = "Reklámok"


'sysCaptions_surfer_expression(23) = "min. %(var1) perc max: %(var2) perc"
'sysCaptions_surfer_expression(24) = "Rövidítés (max 4)"
'sysCaptions_surfer_expression(25) = "Rövid infóban"


'sysCaptions_common_metadata(278) = "Kompaktálás"
'sysCaptions_common_metadata(279) = "Új kategória"
'sysCaptions_common_metadata(280) = "Kategória törlése"
'sysCaptions_common_metadata(281) = "Idõsávok és sorrend"




'sysCaptions_surfer_expression(26) = "%(var1). csoport"
'sysCaptions_surfer_expression(27) = "Típus"
'sysCaptions_surfer_expression(28) = "RDS szöveg"



'sysCaptions_common_warning(42) = "Sajnálom, a licensz kulcs érvénytelen. Kérlek, fordulj a 42NET disztribútorhoz!"
'sysCaptions_common_warning(42) = "Sorry, the license key has expired. Please contact your 42NET distributor!"

'******************************************************************************************
' 2012.10.10
'******************************************************************************************

'sysCaptions_admintools_expression(35) = "Napló bezárása"

'sysCaptions_common_expression(24) = "Rövidítés (max 4)"
'sysCaptions_common_expression(25) = "Rövid infóban"

'******************************************************************************************
' 2012.10.12
'******************************************************************************************
'sysCaptions_common_expression(164) = "Blokk"
'sysCaptions_switchout_log(19) = "ORM: xml diszpó letöltése"
'sysCaptions_switchout_log(20) = "ORM: párhuzamos port parancs %(var1) érkezett a %(var2) regiszterre"
'sysCaptions_switchout_log(21) = "ORM: fájl betöltése mûsorlistába"
'sysCaptions_switchout_log(22) = "ORM: a legközelebbi blokk (%(var1)) túl távol helyezkedik el (%(var2))"
'sysCaptions_switchout_log(23) = "ORM: a legközelebbi blokk %(var1) (%(var2))"
'sysCaptions_switchout_log(24) = "ORM: a blokk üres"
'
'sysCaptions_switchout_log(25) = "ORM: a %(var1) napra szóló mûsorlista beolvasva"
'sysCaptions_switchout_log(26) = "ORM: összesen %(var1) db blokk"
'sysCaptions_switchout_log(27) = "ORM: összesen %(var1) db hanganyag"
'sysCaptions_switchout_log(28) = "ORM: mûsorlista elõkészítése lejátszásra"
'sysCaptions_switchout_log(29) = "ORM: tétel elindult"
'sysCaptions_switchout_log(30) = "ORM: belehallgatás indítása"
'sysCaptions_switchout_log(31) = "ORM: DTMF recognizer parancs érkezett"
'sysCaptions_switchout_expression(17)="ORM teszt"

'
'sysCaptions_switchout_expression(18) = "Max. blokk távolság"
'sysCaptions_switchout_expression(19) = "Kitöltõ hanganyag"
'sysCaptions_switchout_expression(20) = "Státusz regiszter"
'sysCaptions_switchout_expression(21) = "Inverz parancsok"
'sysCaptions_switchout_expression(22) = "Soros port"

'sysCaptions_common_warning(44) = "Válasszon CLX kategóriát"
'sysCaptions_common_expression(165) = "%(var1) óra"

'sysCaptions_common_expression(27) '"Típus"
'sysCaptions_common_expression(28) '"RDS szöveg"
