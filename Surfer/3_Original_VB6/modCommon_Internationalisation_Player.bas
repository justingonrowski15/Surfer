Attribute VB_Name = "modCommon_Internationalisation_Player"
Option Explicit

' log
Public sysCaptions_player_log(120) As String

' login
Public sysCaptions_player_start(51) As String

' interaction
Public sysCaptions_player_warning(70) As String
Public sysCaptions_player_question(30) As String
Public sysCaptions_player_expression(130) As String



Public Sub setLanguagePlayer_English()
On Error GoTo ErrorHandler
     
    '*******************************************************************************
    '*** LOGIN English
    '*******************************************************************************
    ' player load
    sysCaptions_player_start(0) = "Loading Player..."
    sysCaptions_player_start(1) = "Player database..."
    sysCaptions_player_start(2) = "Sound system..."
    
    sysCaptions_player_start(3) = "Other settings..."
    sysCaptions_player_start(4) = "Songs database..."
    sysCaptions_player_start(5) = "Player database..."
    sysCaptions_player_start(6) = "Player3..."
    
    ' player start
    sysCaptions_player_start(7) = "Radio data ..."
    sysCaptions_player_start(8) = "Enviroment settings ..."
    sysCaptions_player_start(9) = "Waveform settings ..."
    sysCaptions_player_start(10) = "Enviroment settings 1 ..."
    sysCaptions_player_start(11) = "Enviroment settings 2 ..."
    sysCaptions_player_start(12) = "Enviroment settings 3 ..."
    sysCaptions_player_start(13) = "Importing songs database..."
    sysCaptions_player_start(14) = "Importing jingle groups..."
    sysCaptions_player_start(15) = "Importing jingle compilations ..."
    sysCaptions_player_start(16) = "Importing jingle database .. "
    sysCaptions_player_start(17) = "Jingle cart ..."
    sysCaptions_player_start(18) = "Importing CLX groups ..."
    sysCaptions_player_start(19) = "Importing CLX compilations ..."
    sysCaptions_player_start(20) = "Importing Voice groups ..."
    sysCaptions_player_start(21) = "News jobs ..."
    sysCaptions_player_start(22) = "Commercials jobs ..."
    sysCaptions_player_start(23) = "Jingle cart ..."
    sysCaptions_player_start(24) = "Loading playlist ..."
    
    sysCaptions_player_start(25) = "Loading CLX times ..."
    sysCaptions_player_start(26) = "Loading news ..."
    sysCaptions_player_start(27) = "Loading commercials..."
    
    ' back to player load
    sysCaptions_player_start(28) = "Loading FadeEditor ..."
    sysCaptions_player_start(29) = "Loading SoundBrowser ..."
    
    ' sound source
    sysCaptions_player_start(31) = "List of performers ..."
    sysCaptions_player_start(32) = "List of style ..."
    sysCaptions_player_start(33) = "List of category ..."
    sysCaptions_player_start(34) = "List of languages ..."
    sysCaptions_player_start(35) = "List of tempo ..."
    sysCaptions_player_start(36) = "List of publisher ..."
    sysCaptions_player_start(37) = "List of authors ..."
    sysCaptions_player_start(38) = "List of songs ..."
    sysCaptions_player_start(39) = "Wav folders ..."
    sysCaptions_player_start(40) = "List of jingles ..."
    sysCaptions_player_start(41) = "CLX groups ..."
    sysCaptions_player_start(42) = "CLX pictures ..."
    sysCaptions_player_start(43) = "CLX RDS ..."
    sysCaptions_player_start(44) = "List of CLX ..."
    sysCaptions_player_start(45) = "List of voices ..."
    sysCaptions_player_start(46) = "List of EXT voices ..."
    
    ' back to player load
    sysCaptions_player_start(47) = "Closing databases ..."
    sysCaptions_player_start(48) = "Other settings ..."
    sysCaptions_player_start(49) = "Loading Receditor ..."
    
    sysCaptions_player_start(50) = "Start Player ..."
    
    '*******************************************************************************
    '*** INTERACTIONS warnings English
    '*******************************************************************************
    sysCaptions_player_warning(0) = ""
    sysCaptions_player_warning(1) = ""
    sysCaptions_player_warning(2) = ""
    sysCaptions_player_warning(3) = ""
    sysCaptions_player_warning(4) = ""
    sysCaptions_player_warning(5) = ""
    sysCaptions_player_warning(6) = ""
    sysCaptions_player_warning(7) = ""
    sysCaptions_player_warning(8) = ""
    sysCaptions_player_warning(9) = ""
    sysCaptions_player_warning(10) = ""
    sysCaptions_player_warning(11) = ""
    sysCaptions_player_warning(12) = ""
    sysCaptions_player_warning(13) = ""
    sysCaptions_player_warning(14) = ""
    sysCaptions_player_warning(15) = ""
    sysCaptions_player_warning(16) = ""
    sysCaptions_player_warning(17) = "Move items in playlist\nYou must close FIX START settings first (OK button)"
    sysCaptions_player_warning(18) = ""
    sysCaptions_player_warning(19) = "You can't delete clock start"
    sysCaptions_player_warning(20) = "Refresh of following LOCKED clocks was unsuccessful:"
    sysCaptions_player_warning(21) = "Playlist is created in previous version of 42NET. Please contact your system administrator!"
    sysCaptions_player_warning(22) = "Load/save playlist\nYou must close FadeEditor first (OK button)"
    sysCaptions_player_warning(23) = "FIX START setttings\nYou must close FadeEditor first (OK button)"
    sysCaptions_player_warning(24) = "You must specify later time than actual!"
    sysCaptions_player_warning(25) = ""
    sysCaptions_player_warning(26) = ""
    sysCaptions_player_warning(27) = ""
    sysCaptions_player_warning(28) = ""
    sysCaptions_player_warning(29) = ""
    sysCaptions_player_warning(30) = ""
    sysCaptions_player_warning(31) = "Pick a date!"
    sysCaptions_player_warning(32) = "Please stop play before quitting!"
    sysCaptions_player_warning(33) = "Please save changes before quitting!"
    
    sysCaptions_player_warning(34) = "Current radio playlist: "
    sysCaptions_player_warning(35) = "Before You load commercials, You must load playlist: "
    sysCaptions_player_warning(36) = "Before You load news, You must load playlist: "
    sysCaptions_player_warning(37) = ""
    sysCaptions_player_warning(38) = ""
    sysCaptions_player_warning(39) = ""
    
    sysCaptions_player_warning(40) = "Missing commercials dispo!"
    sysCaptions_player_warning(41) = "Deleting blocks"
    sysCaptions_player_warning(42) = "Missing station logo"
    sysCaptions_player_warning(43) = "Can't find logo "
    sysCaptions_player_warning(44) = ""
    sysCaptions_player_warning(45) = ""
    sysCaptions_player_warning(46) = "No prep. playlist"
    sysCaptions_player_warning(47) = "Can't find default clx group of commercials. Please, check CLX group settings!"
    sysCaptions_player_warning(48) = ""
    sysCaptions_player_warning(49) = ""
    sysCaptions_player_warning(50) = ""
    sysCaptions_player_warning(51) = ""
    sysCaptions_player_warning(52) = "CHECK THIS PLAYLIST ITEM!!!"
    sysCaptions_player_warning(53) = "This item is set to fix start.\nPlease, delete fix timing first!"
    sysCaptions_player_warning(54) = ""
    sysCaptions_player_warning(55) = ""
    sysCaptions_player_warning(56) = ""
    sysCaptions_player_warning(57) = ""
    sysCaptions_player_warning(58) = " !!! CHECK THIS ITEM IN FadeEditor!!!"
    sysCaptions_player_warning(59) = "You can't replace Commercials CLX"
    sysCaptions_player_warning(60) = "You can't edit Commercials CLX"
    
    sysCaptions_player_warning(61) = "Refresh Wav item in playlist\nYou must close FadeEditor first (OK button)"
    
    sysCaptions_player_warning(62) = "start jingle missing: "
    sysCaptions_player_warning(63) = "loop jingle missing:"
    sysCaptions_player_warning(64) = "ending jingle missing: "
    
    sysCaptions_player_warning(65) = ""
    
    sysCaptions_player_warning(66) = "You can't replace this Playlist item!\nIt is set to must play"
    sysCaptions_player_warning(67) = ""
    
    
    '*******************************************************************************
    '*** INTERACTIONS question English
    '*******************************************************************************
    sysCaptions_player_question(0) = "Player is already running!\nDo you really want to run program in separate instance?"
    sysCaptions_player_question(1) = "Please, check soundcard settings in AdminTools!" ' & vbNewLine & defSndCrd1 & " " & defSndCrd2 & " " & defSndCrd3 & " " & defSndCrdPFL
    sysCaptions_player_question(2) = ""
    sysCaptions_player_question(3) = ""
    sysCaptions_player_question(4) = ""
    sysCaptions_player_question(5) = ""
    sysCaptions_player_question(6) = ""
    sysCaptions_player_question(7) = ""
    sysCaptions_player_question(8) = ""
    sysCaptions_player_question(9) = ""
    sysCaptions_player_question(10) = "" 'Are you sure you want to insert selected item before NEXT item?"
    sysCaptions_player_question(11) = "Would you like to reenable selected playlist item?"
    sysCaptions_player_question(12) = "You must close FadeEditor first (OK button). Would you like to proceed?"
    sysCaptions_player_question(13) = ""
    sysCaptions_player_question(14) = ""
    sysCaptions_player_question(15) = "Attempt to click panic button, are you sure?"
    sysCaptions_player_question(16) = "Caution, play will stop!"
    sysCaptions_player_question(17) = "Restart connections?"
    sysCaptions_player_question(18) = ""
    sysCaptions_player_question(19) = ""
    sysCaptions_player_question(20) = "Would you like to set Next item by actual time?" '"Valóban helyezzem át a következõ lejátszandó (Next) tételt az aktuális idõpont szerinti pozícióra?"
    sysCaptions_player_question(21) = "Would you like to set Player to OnAir mode?"
    sysCaptions_player_question(22) = "Would you like to set Player to Online Editor mode?"
    sysCaptions_player_question(23) = "Surfer is disabled on this workstation\nWould you like to enable temporary Surfer?"
    
    '*******************************************************************************
    '*** INTERACTIONS expression English
    '*******************************************************************************
    
    sysCaptions_player_expression(0) = "Load playlist"
    sysCaptions_player_expression(1) = "All day"
    sysCaptions_player_expression(2) = "Commercials"
    sysCaptions_player_expression(3) = "News"
    sysCaptions_player_expression(4) = "Change DATE"
    
    ' settings
    sysCaptions_player_expression(5) = "Settings"
    
    sysCaptions_player_expression(6) = "Scroll enabled"
    sysCaptions_player_expression(7) = "Level meters on"
    sysCaptions_player_expression(8) = "Mixer controls enabled"
    sysCaptions_player_expression(9) = "Insert item with double click"
    sysCaptions_player_expression(10) = "PLAY commands with keyboard"
    sysCaptions_player_expression(11) = ""
    sysCaptions_player_expression(12) = ""
    sysCaptions_player_expression(13) = ""
    sysCaptions_player_expression(14) = ""
    sysCaptions_player_expression(15) = ""
    sysCaptions_player_expression(16) = "Big intro display"
    sysCaptions_player_expression(17) = "Fix start with FadeOut"
    
    ' system settings
    sysCaptions_player_expression(20) = "System settings"
    sysCaptions_player_expression(21) = "Reload system settings"
    
    sysCaptions_player_expression(22) = ""
    sysCaptions_player_expression(23) = "Panic button !!!"
    sysCaptions_player_expression(24) = "Reconnect"
    sysCaptions_player_expression(25) = "EXIT"
    
    sysCaptions_player_expression(26) = ""
    sysCaptions_player_expression(27) = ""
    sysCaptions_player_expression(28) = ""
    sysCaptions_player_expression(29) = "OPTIONS"  ' hour options
    
    ' song info
    sysCaptions_player_expression(30) = "MIXER"
    sysCaptions_player_expression(31) = "CLX"
    sysCaptions_player_expression(32) = "TEXT"
    sysCaptions_player_expression(33) = "PLAYLIST"
    sysCaptions_player_expression(34) = "LOG"
    sysCaptions_player_expression(35) = "SWITCH"
    sysCaptions_player_expression(36) = "RESRV"
    sysCaptions_player_expression(37) = ""
    
    sysCaptions_player_expression(38) = "save previous clock"
    sysCaptions_player_expression(39) = "save %(var1) clock"
    sysCaptions_player_expression(40) = "load %(var1). clock"
    sysCaptions_player_expression(41) = "load clocks from %(var1)"
    
    sysCaptions_player_expression(42) = "lock clock %(var1)"
    sysCaptions_player_expression(43) = "unlock clock %(var1)"
    sysCaptions_player_expression(44) = "Next fix item"
    sysCaptions_player_expression(45) = ""
    
    sysCaptions_player_expression(45) = "copy clock %(var1)"

    
    sysCaptions_player_expression(46) = "late"
    sysCaptions_player_expression(47) = "plus"
    
    sysCaptions_player_expression(48) = "paste clock %(var1) to clock %(var2)"
    
    sysCaptions_player_expression(49) = "time counter"
    sysCaptions_player_expression(50) = "PREP. PLAYLIST"
    
    sysCaptions_player_expression(60) = "In %(var1) playlist loaded in %(var2) seconds"
    sysCaptions_player_expression(64) = "In %(var1) between %(var2) and %(var3), %(var4) commercials loaded in %(var5) seconds"
    sysCaptions_player_expression(65) = "In %(var1) between %(var2) and %(var3), %(var4) news loaded in %(var5) seconds"
    sysCaptions_player_expression(66) = "loading %(var1). clock"
    sysCaptions_player_expression(67) = ""
    sysCaptions_player_expression(68) = "In %(var1) refresh clx"
    
    sysCaptions_player_expression(69) = "%(var1).clock saved"
    sysCaptions_player_expression(70) = "can't save clock: "
    sysCaptions_player_expression(71) = "TODAY"
    sysCaptions_player_expression(72) = "TOMORROW"
    sysCaptions_player_expression(73) = "TOD"
    sysCaptions_player_expression(74) = "TOM"
    
    ' refresh clx
    sysCaptions_player_expression(76) = "CLX refresh completed"
    sysCaptions_player_expression(77) = "Can' t refresh CLX block"
    sysCaptions_player_expression(78) = "Error code: "
    
    sysCaptions_player_expression(79) = "Save clocks"
    
    sysCaptions_player_expression(81) = "Show Next cue errors"
    sysCaptions_player_expression(82) = "Enable deleting Must play items"
    
    sysCaptions_player_expression(84) = "Disable PFL"
     
    sysCaptions_player_expression(87) = "intro"
    sysCaptions_player_expression(88) = "remain"
    sysCaptions_player_expression(89) = "elapsed"
     
    sysCaptions_player_expression(93) = "LOCAL"
    sysCaptions_player_expression(94) = "EXTERNAL"
    
    sysCaptions_player_expression(100) = "Refresh database"
    sysCaptions_player_expression(101) = "Load playlist"
    sysCaptions_player_expression(102) = "Record Voicetrack"
    sysCaptions_player_expression(103) = "Delete playlist item"
    sysCaptions_player_expression(104) = "Mixer and event log"
    sysCaptions_player_expression(105) = "Swith out"
    sysCaptions_player_expression(106) = "Settings"
    
    sysCaptions_player_expression(107) = "OnAir change"
    sysCaptions_player_expression(108) = "Next OnAir" 'Következõ tétel: "
    
    sysCaptions_player_expression(109) = "Every clock"
    sysCaptions_player_expression(110) = "Save playlist"
    
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguagePlayer_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguagePlayer_Log()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** LOG English
    '*******************************************************************************
    sysCaptions_player_log(0) = "bad transfer command"
    sysCaptions_player_log(1) = "next is later than last"
    sysCaptions_player_log(2) = "fadeeditor cant' find: "
    sysCaptions_player_log(3) = "wait exchange"
    sysCaptions_player_log(4) = "wait dump"
    
    sysCaptions_player_log(5) = "switch between local and server path"
    sysCaptions_player_log(6) = "try switch back to server path"
    sysCaptions_player_log(7) = "switch to local files"
    sysCaptions_player_log(8) = "hello server i'm back again"
    sysCaptions_player_log(9) = "still can't switch back to server path"
    sysCaptions_player_log(10) = "switch reserve editor to onair mode"
    sysCaptions_player_log(11) = "midnight load"
    
    sysCaptions_player_log(12) = "createNextCommand now played is 0"
    sysCaptions_player_log(13) = "wait save"
    sysCaptions_player_log(14) = "update during midnight load"
    sysCaptions_player_log(15) = "update day is not loaded"
    sysCaptions_player_log(16) = "update for tomorrow that is not loaded"
    sysCaptions_player_log(17) = "Switch to OnAir mode: "
    sysCaptions_player_log(18) = "unknown update caller"
    sysCaptions_player_log(20) = "onair says: please load playlist:"
    
    sysCaptions_player_log(21) = "new day is:"
    sysCaptions_player_log(22) = "retrieve position from:"
    sysCaptions_player_log(23) = "unknown receivedEditorCommand"
    sysCaptions_player_log(24) = "mirror arrived too early"
    sysCaptions_player_log(25) = "no mirror data"
    sysCaptions_player_log(26) = "can't find onAirPie component" '"Nem található az onAirPie komponens" '""
    sysCaptions_player_log(27) = "switch to OnAir mode"
    sysCaptions_player_log(28) = "switch to online Editor mode"
    sysCaptions_player_log(29) = "unknown FaderStart Output command: "
    
    sysCaptions_player_log(30) = "first valid sound: none found, stop Play"
    sysCaptions_player_log(31) = "clx update: updated item is prior to actually played, do nothing"
    sysCaptions_player_log(32) = "can't delete item, not found"
    sysCaptions_player_log(33) = "retrieve length 2nd time:"
    sysCaptions_player_log(34) = "can't switch: set player as master!"
    sysCaptions_player_log(35) = "Already started: "
    sysCaptions_player_log(36) = "faderstart not found"
    sysCaptions_player_log(37) = "multi remote not found"
    sysCaptions_player_log(38) = "not found:"
    sysCaptions_player_log(39) = "no clx data"
    
    sysCaptions_player_log(40) = "playlist saved"
    sysCaptions_player_log(41) = "wav update arrived:"
    sysCaptions_player_log(42) = "wav items updated:"
    sysCaptions_player_log(43) = "wav update: none wav file updated"
    sysCaptions_player_log(44) = "wav length changed!"
    sysCaptions_player_log(45) = "wav refresh result: "
    sysCaptions_player_log(46) = "clx update: try set late updated clx as next item"
    sysCaptions_player_log(47) = "clx update: faulty CLX load, ID="
    sysCaptions_player_log(48) = "next fix auto start:"
    sysCaptions_player_log(49) = "fix start not found"
    
    sysCaptions_player_log(50) = "switch to common from timeout"
    sysCaptions_player_log(51) = "fix start: fixed item arrived later in:"
    sysCaptions_player_log(52) = "fix start: no more reserve song, Play"
    sysCaptions_player_log(53) = "unknown connection command"
    sysCaptions_player_log(54) = "unknown mirror data"
    sysCaptions_player_log(55) = "reconnect to FNServer"
    sysCaptions_player_log(56) = "remote commercials update"
    sysCaptions_player_log(57) = "commercials connected"
    sysCaptions_player_log(58) = "switchOut connected"
    sysCaptions_player_log(59) = "switch to local:"
    
    sysCaptions_player_log(60) = "switch back to common programme"
    sysCaptions_player_log(61) = "switchOut: not arrived whole length command!"
    sysCaptions_player_log(62) = "multi remote connected"
    sysCaptions_player_log(63) = "unknown player sck command"
    sysCaptions_player_log(64) = "switchOut connection closed"
    sysCaptions_player_log(65) = "editor connection closed"
    sysCaptions_player_log(66) = "multiremote connection close"
    sysCaptions_player_log(67) = "switchOut: no connection"
    sysCaptions_player_log(68) = "log connected"
    sysCaptions_player_log(69) = "fnServer connected"
    
    sysCaptions_player_log(70) = "fnServer connected as station"
    sysCaptions_player_log(71) = "unknown log sck command"
    sysCaptions_player_log(72) = "fnServer connection closed"
    sysCaptions_player_log(73) = "unknown multiremote command"
    sysCaptions_player_log(74) = "switchOut can't connect, SLAVE is not on"
    sysCaptions_player_log(75) = "can't delete playlist item during previous deleting session"
    sysCaptions_player_log(76) = "reinit soundcards"
    sysCaptions_player_log(77) = "fnServer already connected"
    sysCaptions_player_log(78) = "Player started from: "
    sysCaptions_player_log(79) = "switchOut: more than 20 minutes from nearest local window:"
    
    sysCaptions_player_log(80) = "switchOut: there is no playlist item in local block:" '"nincs lejátszandó tétel a local ablakban:
    sysCaptions_player_log(81) = "switchOut: can't find local block"
    sysCaptions_player_log(82) = "switch back: playlist end reached"
    sysCaptions_player_log(83) = "insert reserve song from own clock"
    sysCaptions_player_log(84) = "insert reserve song from other clock"
    sysCaptions_player_log(85) = "auto insert:"
    sysCaptions_player_log(86) = "no more reserve songs"
    sysCaptions_player_log(87) = "timecounter is off, can't auto manage overflow in clock"
    sysCaptions_player_log(88) = "fadeeditor is on, can't auto manage overflow in clock"
    sysCaptions_player_log(89) = "under clx editing can't auto manage overflow in clock"
    
    sysCaptions_player_log(90) = "in idle mode can't auto manage overflow in clock"
    sysCaptions_player_log(91) = "auto manage overflow in clock:"
    sysCaptions_player_log(92) = "can't auto manage overflow in clock, next item is later than clock next start"
    sysCaptions_player_log(93) = "can't auto manage overflow in clock, next item is not in actual clock"
    sysCaptions_player_log(94) = "can't auto manage overflow in clock, difference is more than"
    sysCaptions_player_log(95) = "must delete"
    sysCaptions_player_log(96) = "no need to delete"
    sysCaptions_player_log(97) = "must fill"
    sysCaptions_player_log(98) = "no need to fill"
    sysCaptions_player_log(99) = "no need to auto manage overflow in clock"
    
    sysCaptions_player_log(100) = "auto delete:"
    sysCaptions_player_log(101) = "no reserve jingle in clock, add first available"
    sysCaptions_player_log(102) = "can't insert, place is after next" '!!!
    sysCaptions_player_log(103) = "can't collect last items in day, next item is not in last clock"
    sysCaptions_player_log(104) = "fill slave blocks"
    sysCaptions_player_log(105) = "no need to change"
    sysCaptions_player_log(106) = "replace master command for block"
    sysCaptions_player_log(107) = "calculate block times in master:"
    sysCaptions_player_log(108) = ""
    sysCaptions_player_log(109) = ""
    
    sysCaptions_player_log(110) = ""
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguagePlayer_Log: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguagePlayer_Hungarian()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** LOGIN Hungarian
    '*******************************************************************************
    ' player load
    sysCaptions_player_start(0) = "Player megnyitása ..."
    sysCaptions_player_start(1) = "Player adatbázis ..."
    sysCaptions_player_start(2) = "Hangrendszer ..."
    
    sysCaptions_player_start(3) = "Egyéb beállítások ..."
    sysCaptions_player_start(4) = "Dalok adatbázis ..."
    sysCaptions_player_start(5) = "Player adatbázis ..."
    sysCaptions_player_start(6) = "Player3 ... "
    
    ' player start
    sysCaptions_player_start(7) = "Rádió adatai ..."
    sysCaptions_player_start(8) = "Rendszer környezet ..."
    sysCaptions_player_start(9) = "Waveform beállítások ..."
    sysCaptions_player_start(10) = "Rendszer környezet 1 ..."
    sysCaptions_player_start(11) = "Rendszer környezet 2 ..."
    sysCaptions_player_start(12) = "Rendszer környezet 3 ..."
    sysCaptions_player_start(13) = "Dal adatbázis importálása ..."
    sysCaptions_player_start(14) = "Szignál csoportok importálása ..."
    sysCaptions_player_start(15) = "Szignál összeállítások importálása ..."
    sysCaptions_player_start(16) = "Szignál adatbázis importálása ..."
    sysCaptions_player_start(17) = "Jingle paletta ..."
    sysCaptions_player_start(18) = "CLX csoportok importálása ..."
    sysCaptions_player_start(19) = "CLX összeállítások importálása ..."
    sysCaptions_player_start(20) = "Voice csoportok importálása ..."
    sysCaptions_player_start(21) = "Hír feladatok ..."
    sysCaptions_player_start(22) = "Reklám feladatok ..."
    sysCaptions_player_start(23) = "Jingle paletta ..."
    sysCaptions_player_start(24) = "Mûsorlista beolvasása ..."
    
    sysCaptions_player_start(25) = "CLX idõk beolvasása ..."
    sysCaptions_player_start(26) = "Hírek beolvasása ..."
    sysCaptions_player_start(27) = "Reklámok beolvasása ..."
    
    ' back to player load
    sysCaptions_player_start(28) = "FadeEditor megnyitása ..."
    sysCaptions_player_start(29) = "SoundBrowser megnyitása ..."
    
    ' sound source
    sysCaptions_player_start(31) = "Elõadók lista ..."
    sysCaptions_player_start(32) = "Stílus lista ..."
    sysCaptions_player_start(33) = "Kategória lista ..."
    sysCaptions_player_start(34) = "Nyelv lista ..."
    sysCaptions_player_start(35) = "Tempó lista ..."
    sysCaptions_player_start(36) = "Kiadó lista ..."
    sysCaptions_player_start(37) = "Szerzõ lista ..."
    sysCaptions_player_start(38) = "Dal lista ..."
    sysCaptions_player_start(39) = "Mp3 mappák ..."
    sysCaptions_player_start(40) = "Szignál lista ..."
    sysCaptions_player_start(41) = "CLX csoportok ..."
    sysCaptions_player_start(42) = "CLX képek ..."
    sysCaptions_player_start(43) = "CLX RDS ..."
    sysCaptions_player_start(44) = "CLX lista ..."
    sysCaptions_player_start(45) = "Voice lista ..."
    sysCaptions_player_start(46) = "EXT Voice lista ..."
    
    ' back to player load
    sysCaptions_player_start(47) = "Adatbázisok lezárása ..."
    sysCaptions_player_start(48) = "Egyéb beállítások ..."
    sysCaptions_player_start(49) = "Egyéb beállítások ..."
    
    sysCaptions_player_start(50) = "Program indítása ..."
     
    '*******************************************************************************
    '*** INTERACTIONS warnings Hungarian
    '*******************************************************************************
    sysCaptions_player_warning(0) = ""
    sysCaptions_player_warning(1) = ""
    sysCaptions_player_warning(2) = ""
    sysCaptions_player_warning(3) = ""
    sysCaptions_player_warning(4) = ""
    sysCaptions_player_warning(5) = ""
    sysCaptions_player_warning(6) = ""
    sysCaptions_player_warning(7) = ""
    sysCaptions_player_warning(8) = ""
    sysCaptions_player_warning(9) = ""
    sysCaptions_player_warning(10) = ""
    sysCaptions_player_warning(11) = ""
    sysCaptions_player_warning(12) = ""
    sysCaptions_player_warning(13) = ""
    sysCaptions_player_warning(14) = ""
    sysCaptions_player_warning(15) = ""
    sysCaptions_player_warning(16) = ""
    sysCaptions_player_warning(17) = "Ehhez a mûvelethez zárja be a FIX START ablakot (OK gomb)"
    sysCaptions_player_warning(18) = ""
    sysCaptions_player_warning(19) = "Az óraforduló nem törölhetõ"
    sysCaptions_player_warning(20) = "Zárolt órát frissítettek:"
    sysCaptions_player_warning(21) = "A mûsorlista a 42NET korábbi verziójával készült. Keresse fel a rendszeradminisztrátort!"
    sysCaptions_player_warning(22) = "Mûsor mentéséhez/beolvasásához zárja be a keverõablakot (OK gomb)"
    sysCaptions_player_warning(23) = "FIX START állításához zárja be a keverõablakot (OK gomb)"
    sysCaptions_player_warning(24) = "Csak az aktuálisnál késõbbi idõpont adható meg!"
    sysCaptions_player_warning(25) = ""
    sysCaptions_player_warning(26) = ""
    sysCaptions_player_warning(27) = ""
    sysCaptions_player_warning(28) = ""
    sysCaptions_player_warning(29) = ""
    sysCaptions_player_warning(30) = ""
    sysCaptions_player_warning(31) = "Válassza ki a dátumot!"
    sysCaptions_player_warning(32) = "Kilépéshez állítsa meg a lejátszást!"
    sysCaptions_player_warning(33) = "Kilépés elõtt mentse a szerkesztett órákat"
    
    sysCaptions_player_warning(34) = "Jelenlegi rádió mûsora: "
    sysCaptions_player_warning(35) = "Mielõtt beolvasná a reklámokat, olvassa be a mûsort: "
    sysCaptions_player_warning(36) = "Mielõtt beolvasná a híreket, olvassa be a mûsort: "
    sysCaptions_player_warning(37) = ""
    sysCaptions_player_warning(38) = ""
    sysCaptions_player_warning(39) = ""
    sysCaptions_player_warning(40) = "Hiányzik a reklám diszpó!"
    sysCaptions_player_warning(41) = "A blokkokat törlöm"
    sysCaptions_player_warning(42) = "Nincs beállított logo"
    sysCaptions_player_warning(43) = "A beállított logo nem található "
    sysCaptions_player_warning(44) = ""
    sysCaptions_player_warning(45) = ""
    sysCaptions_player_warning(46) = "Nincs bizt. mûsorlista."
    sysCaptions_player_warning(47) = "Nincs alapértelmezett reklám mûsorelem-csoport! Ellenõrizze a Mûsorelem-csoport beállításokat!"
    sysCaptions_player_warning(48) = "" 'Tétel mûsorlistába helyezéséhez zárja be a CLX ablakot (OK gomb)"
    sysCaptions_player_warning(49) = "" 'INFO tétel csak a NEXT mûsorelem után helyezhetõ!"
    sysCaptions_player_warning(50) = "" 'INFO mûsorlistába helyezéséhez zárja be a keverõablakot (OK gomb)"
    sysCaptions_player_warning(51) = "" 'Insert INFO in playlist\nYou must close CLX container first (OK button)"
    sysCaptions_player_warning(52) = "ELLENÕRIZZE A MÛSORELEMET!!!"
    
    sysCaptions_player_warning(53) = "Fix mûsorelem törlése elõtt törölje a fix idõzítést!"
    
    sysCaptions_player_warning(54) = "" 'CLX tétel törlése csak CLX felvétel módban lehetséges!" ' "Available only in record mode"
    sysCaptions_player_warning(55) = "" 'CLX tétel hosszának beállítása csak CLX felvétel módban lehetséges!"
    sysCaptions_player_warning(56) = "" 'CLX blokk megnyitásához zárja be a keverõablakot! (OK gomb)"
    sysCaptions_player_warning(57) = "" 'Keverõablak megnyitásához zárja be a CLX ablakot! (OK gomb)"
    
    sysCaptions_player_warning(58) = " !!! ELLENÕRIZD A KEVERÉSI PONTOKAT !!!"
    sysCaptions_player_warning(59) = "Reklámblokk nem törölhetõ!"
    sysCaptions_player_warning(60) = "Reklámblokk nem szerkeszthetõ!"
    
    sysCaptions_player_warning(61) = "Wav tétel frissítéséhez zárja be a keverõablakot (OK gomb)"
    
    sysCaptions_player_warning(62) = "kezdõ szignál hiányzik: "
    sysCaptions_player_warning(63) = "aláfestõ szignál hiányzik:"
    sysCaptions_player_warning(64) = "lezáró szignál hiányzik: "
    
    sysCaptions_player_warning(65) = ""
    
    sysCaptions_player_warning(66) = "Ez a mûsorelem nem törölhetõ\nKötelezõ mûsorelem"
    sysCaptions_player_warning(67) = ""
    
    '*******************************************************************************
    '*** INTERACTIONS question Hungarian
    '*******************************************************************************
    sysCaptions_player_question(0) = "Már fut a Player program!\nElindítja új példányban?"
    sysCaptions_player_question(1) = "Ellenõrizze a hangkártya beállításokat az AdminTools programban!" ' & vbNewLine & defSndCrd1 & " " & defSndCrd2 & " " & defSndCrd3 & " " & defSndCrdPFL
    sysCaptions_player_question(2) = ""
    sysCaptions_player_question(3) = ""
    sysCaptions_player_question(4) = ""
    sysCaptions_player_question(5) = ""
    sysCaptions_player_question(6) = ""
    sysCaptions_player_question(7) = ""
    sysCaptions_player_question(8) = ""
    sysCaptions_player_question(9) = ""
    sysCaptions_player_question(10) = "" 'Biztos elé helyezi?"
    sysCaptions_player_question(11) = "Visszaállítja a mûsorelemet?"
    sysCaptions_player_question(12) = "Ez a mûvelet a keverõablak bezárásával jár. Folytatja?"
    sysCaptions_player_question(13) = ""
    sysCaptions_player_question(14) = ""
    sysCaptions_player_question(15) = "Biztos megnyomja a pánik gombot?"
    sysCaptions_player_question(16) = "Vigyázat, a lejátszás megszakad!"
    sysCaptions_player_question(17) = "Figyelés indítása?"
    sysCaptions_player_question(18) = ""
    sysCaptions_player_question(19) = ""
    
    sysCaptions_player_question(20) = "Valóban helyezzem át a következõ lejátszandó (Next) tételt az aktuális idõpont szerinti pozícióra?"
    sysCaptions_player_question(21) = "Átállítja a Playert OnAir módba?"
    sysCaptions_player_question(22) = "Átállítja a Playert Online Editor módba?"
    
    sysCaptions_player_question(23) = "A Surfer nincs engedélyezve ezen a munkaállomáson.\nÁtmenetileg engedélyezi?"
    
    '*******************************************************************************
    '*** INTERACTIONS expression Hungarian
    '*******************************************************************************
    
    sysCaptions_player_expression(0) = "Mûsor beolvasása"
    sysCaptions_player_expression(1) = "Teljes mûsor"
    sysCaptions_player_expression(2) = "Reklámok"
    sysCaptions_player_expression(3) = "Hírek"
    sysCaptions_player_expression(4) = "DÁTUM váltás"
    
    sysCaptions_player_expression(5) = "Rendszer beállítások"
    
    sysCaptions_player_expression(6) = "Görgetés engedélyezve"
    sysCaptions_player_expression(7) = "Keverõpult kijelzõk bekapcsolva"
    sysCaptions_player_expression(8) = "Hangerõszabályzók engedélyezve"
    sysCaptions_player_expression(9) = "Adásbahelyezés dupla kattintással"
    sysCaptions_player_expression(10) = "PLAY parancsok billentyûzettel"
    sysCaptions_player_expression(11) = ""
    sysCaptions_player_expression(12) = ""
    sysCaptions_player_expression(13) = ""
    sysCaptions_player_expression(14) = ""
    sysCaptions_player_expression(15) = ""
    sysCaptions_player_expression(16) = "Nagy intro kijelzõ"
    sysCaptions_player_expression(17) = "Fix start FadeOut-tal"
    
    ' system settings
    sysCaptions_player_expression(20) = "Rendszer beállítások"
    sysCaptions_player_expression(21) = "Rendszer környezet újraolvasása"
    
    sysCaptions_player_expression(22) = ""
    sysCaptions_player_expression(23) = "Pánik gomb !!!"
    sysCaptions_player_expression(24) = "Figyelés bekapcsolása"
    sysCaptions_player_expression(25) = "KILÉPÉS"
    
    sysCaptions_player_expression(26) = ""
    sysCaptions_player_expression(27) = ""
    sysCaptions_player_expression(28) = ""
    
    sysCaptions_player_expression(29) = "OPCIÓK"  ' clock hour options
    
    ' song info
    sysCaptions_player_expression(30) = "MIXER"
    sysCaptions_player_expression(31) = "BLOKK"
    sysCaptions_player_expression(32) = "SZÖVEG"
    sysCaptions_player_expression(33) = "MÛSOR"
    sysCaptions_player_expression(34) = "NAPLÓ"
    sysCaptions_player_expression(35) = "SWITCH"
    sysCaptions_player_expression(36) = "PLUSZ"
    sysCaptions_player_expression(37) = ""
   
    sysCaptions_player_expression(38) = "elõzõ óra mentése"
    sysCaptions_player_expression(39) = "%(var1). óra mentése"
    sysCaptions_player_expression(40) = "%(var1). óra betöltése"
    sysCaptions_player_expression(41) = "Órák betöltése %(var1) órától"
    
    sysCaptions_player_expression(42) = "%(var1). óra zárolása"
    sysCaptions_player_expression(43) = "%(var1). óra engedélyezése"
    sysCaptions_player_expression(44) = "Következõ fix indítás"
    
    sysCaptions_player_expression(45) = "%(var1). óra másolása"
    
    sysCaptions_player_expression(46) = "csúsz"
    sysCaptions_player_expression(47) = "plusz"
    
    sysCaptions_player_expression(48) = "%(var1). óra beillesztése %(var2). órába"
    
    sysCaptions_player_expression(49) = "idõmérõ"
    sysCaptions_player_expression(50) = "BIZT. MÛSORLISTA"
    
    'sysCaptions_player_expression(59) = "Elválasztó"
    
    sysCaptions_player_expression(60) = "%(var1) napon mûsorlista betöltése %(var2) másodperc alatt"
    sysCaptions_player_expression(64) = "%(var1) napon %(var2) és %(var3) között %(var4) db reklám beolvasása %(var5) másodperc alatt"
    sysCaptions_player_expression(65) = "%(var1) napon %(var2) és %(var3) között %(var4) db hír beolvasása %(var5) másodperc alatt"
    sysCaptions_player_expression(66) = "%(var1).óra beolvasása"
    sysCaptions_player_expression(67) = ""
    sysCaptions_player_expression(68) = "%(var1) napon clx frissítés: "
    sysCaptions_player_expression(69) = "%(var1).óra mentve"
    sysCaptions_player_expression(70) = "nem sikerült az óra mentése: "
    sysCaptions_player_expression(71) = "MA"
    sysCaptions_player_expression(72) = "HOLNAP"
    sysCaptions_player_expression(73) = "MA"
    sysCaptions_player_expression(74) = "HOL"
    
    ' refresh clx
    sysCaptions_player_expression(76) = "CLX blokk frissítés érkezett"
    sysCaptions_player_expression(77) = "A CLX blokk frissítése nem sikerült"
    sysCaptions_player_expression(78) = "Hibakód: "
    
    sysCaptions_player_expression(79) = "Órák mentése"
    
    sysCaptions_player_expression(81) = "Next hibák kijelzése"
    sysCaptions_player_expression(82) = "Kötelezõ mûsorelemek törölhetõk" 'Must play törlésének engedélyezése"
    
    sysCaptions_player_expression(84) = "PFL tiltása"
    
    sysCaptions_player_expression(87) = "intro"
    sysCaptions_player_expression(88) = "vissza"
    sysCaptions_player_expression(89) = "eltelt"
    
    'sysCaptions_player_expression(90) = "Esemény"
    'sysCaptions_player_expression(92) = "Idõtartam"
    
    sysCaptions_player_expression(93) = "Helyi"
    sysCaptions_player_expression(94) = "Külsõ"
    
    sysCaptions_player_expression(100) = "Adatbázis frissítése"
    sysCaptions_player_expression(101) = "Mûsorlista"
    sysCaptions_player_expression(102) = "Voicetrack felvétele"
    sysCaptions_player_expression(103) = "Mûsorszám törlése"
    sysCaptions_player_expression(104) = "Keverõpult és napló"
    sysCaptions_player_expression(105) = "Mûsorablakok idõzítése"
    sysCaptions_player_expression(106) = "Beállítások"
    
    sysCaptions_player_expression(107) = "OnAir váltás"
    sysCaptions_player_expression(108) = "Következõ tétel"
    
    sysCaptions_player_expression(109) = "Minden óra"
    sysCaptions_player_expression(110) = "Mûsor mentése"
    
    '*******************************************************************************
    '*** LOG setLanguagePlayer_Hungarian
    '*******************************************************************************
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguagePlayer_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCaptions_Player(ByVal callerForm As Form)
On Error GoTo ErrorHandler
    
    With callerForm
        
        '.cmdMainButton(0).ToolTipText = sysCaptions_player_expression(0)
        .cmdMainButton(1).ToolTipText = sysCaptions_player_expression(101)
        .cmdMainButton(2).ToolTipText = sysCaptions_player_expression(102)
        .cmdMainButton(3).ToolTipText = sysCaptions_player_expression(103)
        .cmdMainButton(5).ToolTipText = sysCaptions_player_expression(104)
        .cmdMainButton(4).ToolTipText = sysCaptions_player_expression(105)
        .cmdMainButton(6).ToolTipText = sysCaptions_player_expression(106)
        
        .cmdQuestion(0).Caption = sysCaptions_common_expression(16)
        .cmdQuestion(1).Caption = sysCaptions_common_expression(17)
        
        .btnHourOptionsCancel.Caption = sysCaptions_common_expression(17)
        
        '.cmdFixSettings(3).Caption = sysButton_player_interaction(0)    'ok
        '.cmdFixSettings(2).Caption = sysButton_player_interaction(2)    'delete
        
        .lblChangeOnAir.Caption = sysCaptions_player_expression(107)
        
        
        ' options read save
        '.lblButtonQuestion(1).Caption = sysCaptions_player_expression(0)
        .btnReadPlaylist(0).Caption = sysCaptions_player_expression(1)
        .btnReadPlaylist(1).Caption = sysCaptions_player_expression(2)
        .btnReadPlaylist(2).Caption = sysCaptions_player_expression(3)
        '.cmdCommonButtonDo(2).Caption = sysCaptions_player_expression(4)
        
        .btnCancelSettings.Caption = sysCaptions_common_expression(17)
        
        ' settings
        .btnSettings(1).Caption = sysCaptions_player_expression(6)
        .btnSettings(3).Caption = sysCaptions_player_expression(7)
        .btnSettings(4).Caption = sysCaptions_player_expression(8)
        .btnSettings(9).Caption = sysCaptions_player_expression(10)
        .btnSettings(10).Caption = sysCaptions_player_expression(16)
        .btnSettings(11).Caption = sysCaptions_player_expression(17)
        
        .btnSettings(13).Caption = sysCaptions_player_expression(81)
        '.btnSettings(14).Caption = sysCaptions_player_expression(82)
        
        .btnSettings(16).Caption = sysCaptions_player_expression(84)
        
        ' system settings
        .btnMainSettingsButton(0).Caption = sysCaptions_player_expression(21)
        .btnMainSettingsButton(1).Caption = sysCaptions_player_expression(23)
        .btnMainSettingsButton(2).Caption = sysCaptions_player_expression(24)
        .btnMainSettingsButton(3).Caption = sysCaptions_player_expression(25)
        
        .cmdPlaylistDay(0).Caption = sysCaptions_player_expression(71)
        .cmdPlaylistDay(1).Caption = sysCaptions_player_expression(72)
      
        .lblBigInfo(2).Caption = sysCaptions_player_expression(49)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCaptions_Player: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Player()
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
                Case "pla_log"
                    If thisID <= UBound(sysCaptions_player_log) Then sysCaptions_player_log(thisID) = xmlLanguageArray_Text(i)
                Case "pla_sta"
                    If thisID <= UBound(sysCaptions_player_start) Then sysCaptions_player_start(thisID) = xmlLanguageArray_Text(i)
                Case "pla_wrn"
                    If thisID <= UBound(sysCaptions_player_warning) Then sysCaptions_player_warning(thisID) = xmlLanguageArray_Text(i)
                Case "pla_qst"
                    If thisID <= UBound(sysCaptions_player_question) Then sysCaptions_player_question(thisID) = xmlLanguageArray_Text(i)
                Case "pla_exp"
                    If thisID <= UBound(sysCaptions_player_expression) Then sysCaptions_player_expression(thisID) = xmlLanguageArray_Text(i)

            End Select
        Next i
    End If

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Player: " & Err.Number)
    Resume ExitFromSub
End Sub


