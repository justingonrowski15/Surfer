Attribute VB_Name = "modCommon_Internationalisation_Editor"
Option Explicit

Public sysCaptions_editor_menu_playlist(21) As String
Public sysCaptions_editor_menu_templates(21) As String
Public sysCaptions_editor_menu_import(20) As String
Public sysCaptions_editor_menu_window(9) As String
Public sysCaptions_editor_menu_tools(20) As String
Public sysCaptions_editor_menu_others(8) As String


Public sysCaptions_editor_templatesettings(30) As String
Public sysCaptions_editor_checkclxsettings(20) As String
Public sysCaptions_editor_deletefromplaylist(20) As String
Public sysCaptions_editor_reservesongs(10) As String
Public sysCaptions_editor_fixstartsettings(12) As String


Public sysCaptions_editor_import(60) As String
Public sysCaptions_editor_statistics(60) As String
Public sysCaptions_editor_selection(60) As String

' interaction
Public sysCaptions_editor_warning(40) As String
Public sysCaptions_editor_question(50) As String
Public sysCaptions_editor_expression(100) As String


Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
    
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageEditor_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
            setLanguageMusicScheduler_English
            
        Case Else
            setLanguageCommon_English
            setLanguageEditor_English
            setLanguageMetadata_English
            setLanguagePermissions_English
            setLanguageMusicScheduler_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageEditor_English()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** Menu English
    '*******************************************************************************
     
    sysCaptions_editor_menu_playlist(0) = "New playlist" '"New playlist (manual)"
    sysCaptions_editor_menu_playlist(1) = "Load playlist"
    sysCaptions_editor_menu_playlist(2) = "Save"
    sysCaptions_editor_menu_playlist(3) = "Save as"
    sysCaptions_editor_menu_playlist(4) = "Save as template"
    sysCaptions_editor_menu_playlist(5) = "Save as temporary playlist"
    sysCaptions_editor_menu_playlist(6) = "Switch templates"
    sysCaptions_editor_menu_playlist(7) = "New playlist (automatic)"
    sysCaptions_editor_menu_playlist(8) = "Playlist statistics"
    
    sysCaptions_editor_menu_playlist(9) = "Clone playlist"
    sysCaptions_editor_menu_playlist(10) = "Create more days at once"
    sysCaptions_editor_menu_playlist(11) = "Export sound"
    sysCaptions_editor_menu_playlist(12) = "Save as backup playlist"
    
    sysCaptions_editor_menu_templates(0) = "New playlist template"
    sysCaptions_editor_menu_templates(1) = "Load playlist template"
    sysCaptions_editor_menu_templates(2) = "Save playlist template"
    sysCaptions_editor_menu_templates(4) = "Edit playlist template"
    
    sysCaptions_editor_menu_import(0) = "Import song structure"
    sysCaptions_editor_menu_import(1) = "Import songs from playlist"
    sysCaptions_editor_menu_import(2) = "Import songs from external selectors "
    sysCaptions_editor_menu_import(3) = "Import songs to database"
    sysCaptions_editor_menu_import(4) = "Import temporary playlist"
    sysCaptions_editor_menu_import(5) = "Load news and commercials"
    'sysCaptions_editor_menu_import(6) = "*Korábbi verziós mûsorlista importálása"
    sysCaptions_editor_menu_import(7) = "Import Cue points"
    sysCaptions_editor_menu_import(8) = "Import jingles and commercials"
    sysCaptions_editor_menu_import(9) = "Import/Export"

    sysCaptions_editor_menu_import(10) = "Export database"
    

    sysCaptions_editor_menu_window(1) = "Sound database"
    sysCaptions_editor_menu_window(2) = "Statistics"
    sysCaptions_editor_menu_window(3) = "Change songs"
    sysCaptions_editor_menu_window(4) = "Rotation"
    sysCaptions_editor_menu_window(5) = "Notepad"
    sysCaptions_editor_menu_window(6) = "Playlist helper"
    sysCaptions_editor_menu_window(8) = "Template helper"

    'sysCaptions_editor_menu_tools(0) = "Settings"
    sysCaptions_editor_menu_tools(1) = "Check songs"
    sysCaptions_editor_menu_tools(2) = "Check length"
    sysCaptions_editor_menu_tools(3) = "Check rotation"
    sysCaptions_editor_menu_tools(4) = "Check cue points"
    sysCaptions_editor_menu_tools(5) = "Check CLX compilations"
    sysCaptions_editor_menu_tools(6) = "Check fix items"
    sysCaptions_editor_menu_tools(7) = "Delete templates"
    sysCaptions_editor_menu_tools(8) = "Playlist: restore points"
    sysCaptions_editor_menu_tools(9) = "Ideiglenes mûsorlisták karbantartása"
    sysCaptions_editor_menu_tools(10) = "Check clocks"
    sysCaptions_editor_menu_tools(11) = "Stop all sound"
    sysCaptions_editor_menu_tools(13) = "Repair performers"

    sysCaptions_editor_menu_others(0) = "Print actual playlist"
    sysCaptions_editor_menu_others(2) = "Log - check commercials"
    sysCaptions_editor_menu_others(3) = "Log - check rotation"
    sysCaptions_editor_menu_others(4) = "Top lists"
    
    sysCaptions_editor_menu_others(7) = "Log - any item"
    sysCaptions_editor_menu_others(8) = "Else"
    
    
    
    
    '*******************************************************************************
    '*** template settings english
    '*******************************************************************************
    sysCaptions_editor_templatesettings(0) = "Template settings"
    
    sysCaptions_editor_templatesettings(1) = "Songs and jingles"
    sysCaptions_editor_templatesettings(2) = "Structure from MusicScheduler"
    sysCaptions_editor_templatesettings(3) = "Custom"
    sysCaptions_editor_templatesettings(4) = "nr of songs"
    sysCaptions_editor_templatesettings(5) = "length of songs"
    sysCaptions_editor_templatesettings(6) = "Music structure"
    
    sysCaptions_editor_templatesettings(7) = "jingles freq."
    sysCaptions_editor_templatesettings(8) = "length of jingles"
    sysCaptions_editor_templatesettings(9) = "selected"
    sysCaptions_editor_templatesettings(10) = "all"
    
    sysCaptions_editor_templatesettings(11) = "Template from Commercials"
    sysCaptions_editor_templatesettings(12) = "Template"
    
    sysCaptions_editor_templatesettings(15) = "Songs first"
    sysCaptions_editor_templatesettings(16) = "Jingles first"
    
    sysCaptions_editor_templatesettings(18) = "Songs and jingles"
    sysCaptions_editor_templatesettings(19) = "Commercials"
    
    
    '*******************************************************************************
    '*** delete from playlist
    '*******************************************************************************

    sysCaptions_editor_deletefromplaylist(0) = "Delete items from playlist"
    sysCaptions_editor_deletefromplaylist(5) = "All CLX"
    sysCaptions_editor_deletefromplaylist(6) = "All commercial CLX"
    sysCaptions_editor_deletefromplaylist(7) = "Empty commercial CLX"
    sysCaptions_editor_deletefromplaylist(9) = "Other items"
    sysCaptions_editor_deletefromplaylist(10) = "Template items (O, J, d, s)"
    sysCaptions_editor_deletefromplaylist(11) = "Interval"
    
   
    '*******************************************************************************
    '*** check clx
    '*******************************************************************************
    sysCaptions_editor_checkclxsettings(0) = "Check CLX compilations"
    sysCaptions_editor_checkclxsettings(1) = "List CLX items"
    sysCaptions_editor_checkclxsettings(3) = "Actualize compilations"
    sysCaptions_editor_checkclxsettings(4) = "Wrong settings"
  
    sysCaptions_editor_checkclxsettings(10) = "Amennyiben változtatott a mûsorelemek beállításain (pl. hanganyagot cserélt), ez a funkció aktualizálja a mûsorelemeket." & vbNewLine & "Elvégzi az aktualizálást?"""
    sysCaptions_editor_checkclxsettings(11) = "Check OK!"
    sysCaptions_editor_checkclxsettings(12) = "No such CLX"
    sysCaptions_editor_checkclxsettings(14) = "Please load playlist or template You wish to check!"
    '*******************************************************************************
    '*** selection english
    '*******************************************************************************
    sysCaptions_editor_selection(0) = "Automatic selection"
    sysCaptions_editor_selection(1) = "Start selection"
    sysCaptions_editor_selection(2) = "Song preference"
    
    sysCaptions_editor_selection(4) = "Selecting songs"
    sysTimeExpression(3) = "clock"
    
    sysCaptions_editor_selection(7) = "The selection is complete."
    
    sysCaptions_editor_selection(10) = "Oldest play"
    sysCaptions_editor_selection(11) = "Infrequent"
    sysCaptions_editor_selection(12) = "No preference"
    sysCaptions_editor_selection(13) = "If no match found"
    sysCaptions_editor_selection(14) = "Choose from category"
    sysCaptions_editor_selection(15) = "Leave empty"
    sysCaptions_editor_selection(16) = "Log selection process"
    sysCaptions_editor_selection(17) = "Jingles frequency"
    sysCaptions_editor_selection(18) = "Force 3rd try"
    sysCaptions_editor_selection(19) = "OK"
    
    sysCaptions_editor_selection(20) = "[day filter     :"
    sysCaptions_editor_selection(21) = "[ previous day  :"
    sysCaptions_editor_selection(22) = "clock] prev play:"
    sysCaptions_editor_selection(23) = "[ song distance:"
    sysCaptions_editor_selection(24) = "clock] last play:"
    sysCaptions_editor_selection(25) = "[ perf distance:"
    sysCaptions_editor_selection(26) = "clock] last play:"
    sysCaptions_editor_selection(27) = "[perf2 distance:"
    sysCaptions_editor_selection(28) = "[perf3 distance:"
    sysCaptions_editor_selection(29) = "logged category:"
    sysCaptions_editor_selection(30) = "logged selection"
    sysCaptions_editor_selection(31) = "Selecting jingles"
    sysCaptions_editor_selection(32) = "Rotation in:"
    sysCaptions_editor_selection(33) = "onair + playlist"
    sysCaptions_editor_selection(34) = "only playlist"
    
    sysCaptions_editor_selection(35) = "Look up days"
    sysCaptions_editor_selection(36) = "External selector"
    sysCaptions_editor_selection(37) = "Trim overflowed on save"
    
    sysCaptions_editor_selection(38) = "Todays rotation"
    sysCaptions_editor_selection(39) = "Hook intervals:"
    
    sysCaptions_editor_selection(40) = "Select music structure"
    sysCaptions_editor_selection(41) = "All day"
    sysCaptions_editor_selection(42) = "Selected clocks"
    sysCaptions_editor_selection(43) = "Every clock"
    sysCaptions_editor_selection(44) = "Delete"
    
    '*******************************************************************************
    '*** common english
    '*******************************************************************************
    
    
    sysCaptions_editor_fixstartsettings(0) = "Playlist item settings"
    
    sysCaptions_editor_fixstartsettings(3) = "AUT STA"
    sysCaptions_editor_fixstartsettings(4) = "DELETE"
    sysCaptions_editor_fixstartsettings(5) = "CLX group"
    sysCaptions_editor_fixstartsettings(6) = "Compilation"
    sysCaptions_editor_fixstartsettings(7) = "Announcer"
    sysCaptions_editor_fixstartsettings(8) = "Show"
    sysCaptions_editor_fixstartsettings(9) = "Must play"
    sysCaptions_editor_fixstartsettings(10) = "Voice group"
    sysCaptions_editor_fixstartsettings(11) = "Start mode"
    
    
    
    
    
    
    
    '*******************************************************************************
    '*** import export
    '*******************************************************************************
    
    sysCaptions_editor_import(0) = "Import songs"
    sysCaptions_editor_import(3) = "Shuffle"
    
    sysCaptions_editor_import(6) = "File"
    sysCaptions_editor_import(7) = "Original files from server"
    sysCaptions_editor_import(8) = "Copy files to export folder"
    sysCaptions_editor_import(9) = "Path in file"
    
    sysCaptions_editor_import(11) = "Output type"
     
    sysCaptions_editor_import(14) = "create teaser (if available)"
    
    sysCaptions_editor_import(15) = "name file by:"
    sysCaptions_editor_import(16) = "original title"
    sysCaptions_editor_import(17) = "42net ID"
    sysCaptions_editor_import(18) = "current order"
    
    sysCaptions_editor_import(19) = "convert to mp3" '"Konvertálás MP3 - ba"
    
    sysCaptions_editor_import(20) = "Teaser path"
    sysCaptions_editor_import(21) = "Picture path"
    
    sysCaptions_editor_import(30) = "Delimiter"
    sysCaptions_editor_import(31) = "Automatic external ID"
    sysCaptions_editor_import(32) = "Import folder"
    sysCaptions_editor_import(33) = "Own folder"
    sysCaptions_editor_import(34) = "Song attributes"
    sysCaptions_editor_import(35) = "Info"
    sysCaptions_editor_import(36) = "Fit"
    sysCaptions_editor_import(37) = "Format file "
    sysCaptions_editor_import(38) = "perf"
    sysCaptions_editor_import(39) = "title"
    sysCaptions_editor_import(40) = "version"
    sysCaptions_editor_import(43) = "extID"
    sysCaptions_editor_import(41) = "Leave current file title"
    sysCaptions_editor_import(42) = "Use ID3 tags"
    
    '*******************************************************************************
    '*** statistics english
    '*******************************************************************************
    
    sysCaptions_editor_statistics(0) = "Rotation"
    sysCaptions_editor_statistics(1) = "Statistics"
    sysCaptions_editor_statistics(2) = "Selection"
    
    sysCaptions_editor_statistics(3) = "Selector"
    sysCaptions_editor_statistics(4) = "On Air"
    
    sysCaptions_editor_statistics(7) = "Actualize rotation"
    
    'sysCaptions_editor_statistics(9) = "AUTOMATIC SELECTION"
    sysCaptions_editor_statistics(10) = "Select one song" 'ELECT ONE SONG"
    sysCaptions_editor_statistics(11) = "More songs" 'ORE SONGS ..."
    sysCaptions_editor_statistics(12) = "Change"
    
    sysCaptions_editor_statistics(13) = "style: -"
    sysCaptions_editor_statistics(14) = "tempo: -"
    sysCaptions_editor_statistics(15) = "language: -"
    sysCaptions_editor_statistics(16) = "day/hour filter: -"
    sysCaptions_editor_statistics(17) = "song max freq.: "
    sysCaptions_editor_statistics(18) = "perf max freq: "
    sysCaptions_editor_statistics(19) = "from yesterday: "
    sysCaptions_editor_statistics(20) = "on air"
    sysCaptions_editor_statistics(21) = "Please load one playlist on selected radio first" 'Válasszon ki egy rádiót!" & vbNewLine & "Tipp: olvassa be egy nap mûsorát."

    sysCaptions_editor_statistics(22) = "Word"
    
    sysCaptions_editor_statistics(30) = "Playlist statistics"
    sysCaptions_editor_statistics(32) = "Sounds"
    sysCaptions_editor_statistics(33) = "CLX items"
    sysCaptions_editor_statistics(34) = "SwitchOut order"
    
    sysCaptions_editor_statistics(35) = "Playlist composition" 'fraPlaylist
    sysCaptions_editor_statistics(36) = "Music composition"
      
    sysCaptions_editor_statistics(38) = "%(var1) songs checked"
    
    sysCaptions_editor_statistics(39) = "Song filters"
    
    sysCaptions_editor_statistics(40) = "Blank song filters"
    sysCaptions_editor_statistics(41) = "Blank song template positions"
    sysCaptions_editor_statistics(42) = "Blank jingle template positions"
    
    
    sysCaptions_editor_statistics(43) = "Clx items checked: %(var1)"
      
    sysCaptions_editor_statistics(44) = "Missing clx sounds"
    
    sysCaptions_editor_statistics(45) = "%(var1) switchOut commands checked"
    sysCaptions_editor_statistics(46) = "Please check following switchOut commands"
    
    sysCaptions_editor_statistics(47) = "%(var1) songs" 'dal összetétele
    sysCaptions_editor_statistics(48) = "Other"
    
    sysCaptions_editor_statistics(49) = "Song/jingle order" ' Dal/szignál sorrend
    
    sysCaptions_editor_statistics(50) = "Blank jingle filters"
    
    '*******************************************************************************
    '*** INTERACTION question english
    '*******************************************************************************
    'sysCaptions_editor_warning(0) = "PlaylistEditor is already running !"
    sysCaptions_editor_warning(1) = "You can't delete this playlist item!"
    sysCaptions_editor_warning(2) = "You can't delete FIX item!"
    sysCaptions_editor_warning(3) = "Can't find default clx group of commercials. Please check CLX group settings!"
    sysCaptions_editor_warning(4) = "Commercials dispo is missing!"
    sysCaptions_editor_warning(5) = "Can't find commercials templates!"
   
    sysCaptions_editor_warning(7) = "Can't find template!"
    
    sysCaptions_editor_warning(10) = "Please save playlist first!"
    sysCaptions_editor_warning(11) = "Please select one or more database you want to export!"
    sysCaptions_editor_warning(12) = "Can't save playlist, missing clocks: "
    sysCaptions_editor_warning(13) = "Can't save template, missing clocks: "
    sysCaptions_editor_warning(14) = "The template already exists. Please, enter another title!"
    sysCaptions_editor_warning(15) = "Can't find deafult playlist template.\nPlease, contact system administrator!"
    sysCaptions_editor_warning(16) = "Can't find templates!\nPlease, contact system administrator!"
    sysCaptions_editor_warning(17) = "Can't find commercials templates!\nPlease, contact system administrator!"
    sysCaptions_editor_warning(18) = "Please select radio station!"
    sysCaptions_editor_warning(19) = "Can't find external playlist file!"
    sysCaptions_editor_warning(20) = "Can't find program folder!"
    sysCaptions_editor_warning(21) = "Can't import songs!"
    sysCaptions_editor_warning(22) = "Please, check target clocks!"
    sysCaptions_editor_warning(23) = "Please, set template and structure settings!"
    sysCaptions_editor_warning(24) = "Please, set playlist date!"
    'sysCaptions_editor_warning(25) = "Missing sounds"
    sysCaptions_editor_warning(26) = "Music structure items not found"
    
    sysCaptions_editor_warning(27) = "PlaylistEditor has determined and fixed one or more missing clocks.!" & vbNewLine & "Please, save playlist with Save as option!"
    
    sysCaptions_editor_warning(29) = "Music structure for selected clock has been deleted in MusicScheduler!\Change song option will use only Category, day filter and follow times."
    
    
    sysCaptions_editor_warning(32) = "Music structure is created ib previous version of 42NET." & vbNewLine & "Please load structure in MusicScheduler and save it!"
    
    sysCaptions_editor_warning(33) = "There is no saved playlist" 'Nincs még elmentett mûsor!"
    
    sysCaptions_editor_warning(34) = "*A dokumentum használatban van. Zárja be a dokumentumot!"
    
    sysCaptions_editor_warning(35) = "*Az összeállítás nem változtatható meg, \nmert az összetett mûsorelembõl\nhiányzanak a következõ hanganyagok"
    sysCaptions_editor_warning(36) = "Please select playlist items you want to delete!"

    sysCaptions_editor_warning(37) = "You have selected past date!"
    sysCaptions_editor_warning(38) = "You can't save playlist of past date!"
    
    '*******************************************************************************
    '*** INTERACTION question english
    '*******************************************************************************
    sysCaptions_editor_question(0) = "Are you sure you want to delete the selected item from playlist?"
    sysCaptions_editor_question(1) = "Are you sure you want to exit?"
    sysCaptions_editor_question(2) = "Would You like to actualize rotation data?"
    
    sysCaptions_editor_question(3) = "The template %(var1) already exists. Do you want to overwrite it?"
    sysCaptions_editor_question(4) = "The playlist for %(var1) already exists. Do you want to overwrite it?"
    sysCaptions_editor_question(5) = "Megállítja a hanganyagok exportját?"
    
    sysCaptions_editor_question(6) = "Playlist has been modified. Do you want to save changes?"
    
    sysCaptions_editor_question(7) = "Would You like to close log?"
    
    sysCaptions_editor_question(8) = "Are you sure you want to delete selected voice file?"
    
    
    sysCaptions_editor_question(10) = "Are you sure you want to delete selected voice category?"
    sysCaptions_editor_question(11) = "Are you sure you want to delete selected CLX?"
    sysCaptions_editor_question(12) = "Are you sure you want to delete?"
    sysCaptions_editor_question(13) = ""
    sysCaptions_editor_question(14) = "Are you sure you want to delete template?"
    sysCaptions_editor_question(15) = ""
    sysCaptions_editor_question(16) = " "
    sysCaptions_editor_question(17) = ""
    sysCaptions_editor_question(18) = "Are you sure you want to delete item?"
    sysCaptions_editor_question(19) = "Are you sure you want to delete performer from song?"
    sysCaptions_editor_question(20) = ""
    sysCaptions_editor_question(21) = ""
    sysCaptions_editor_question(22) = ""
    
    sysCaptions_editor_question(23) = ""
    sysCaptions_editor_question(24) = ""
    sysCaptions_editor_question(25) = "Are you sure you want to delete clx group?"
    
    sysCaptions_editor_question(26) = "Are you sure you want to delete performer group?"
    sysCaptions_editor_question(27) = "Are you sure you want to delete performer from group?"
    sysCaptions_editor_question(28) = "*Elindítja az automatikus Next és FadeOut pontok beállítását?"
    sysCaptions_editor_question(29) = "*További mûsorlisták készítése %(var1) %(var2) alapján?"
    sysCaptions_editor_question(30) = "%(var1) dal hiányzik az adatbázisból,\namelybõl %(var2) darab engedélyezett az automatikus szerkesztésben.\nTöröljük a hiányzó dalok szerkeszthetõségét és elérhetõségét a lejátszóban?"
    sysCaptions_editor_question(31) = "Szerkeszti a %(var1) dal Cue adatait?"
    sysCaptions_editor_question(32) = "Would You like to paste selected playlist items after following item?"
    
    
    sysCaptions_editor_expression(0) = "Saving playlist"
    sysCaptions_editor_expression(1) = "Loading playlist"
    
    sysCaptions_editor_expression(3) = "Loading jingle groups"
    sysCaptions_editor_expression(4) = ""
    sysCaptions_editor_expression(5) = "Loading commercials"
    sysCaptions_editor_expression(6) = "Loading news "
    sysCaptions_editor_expression(7) = "Loading CLX times"
    sysCaptions_editor_expression(8) = "Loading music structures"
    sysCaptions_editor_expression(9) = "Loading jingle structures"
    sysCaptions_editor_expression(10) = "Loading jingle settings"
    
    sysCaptions_editor_expression(11) = "Actualizing rotation"
    sysCaptions_editor_expression(12) = "Copying database..."
    sysCaptions_editor_expression(13) = "today start: "
    sysCaptions_editor_expression(14) = "today end: "
    sysCaptions_editor_expression(15) = "copied database"
    sysCaptions_editor_expression(16) = "prepare: songs on air"
    sysCaptions_editor_expression(17) = "prepare: songs in selection"
    sysCaptions_editor_expression(18) = "prepare: performers on air"
    sysCaptions_editor_expression(19) = "deepness: "
    sysCaptions_editor_expression(20) = "last time in selector: "
    sysCaptions_editor_expression(21) = "last time on air: "
    sysCaptions_editor_expression(22) = "prepare: performers in selection"
    sysCaptions_editor_expression(23) = "performer settings"
    sysCaptions_editor_expression(24) = "other settings"
    sysCaptions_editor_expression(25) = "Loading commercials"
    sysCaptions_editor_expression(26) = "Saving rotation"
    
    sysCaptions_editor_expression(27) = "You can save only clocks after actual time!" & vbNewLine & "Please select Save As option" 'A mûsor nem lett elmentve, mert csak az aktuálisnál késõbbi órákat szerkeszthet!"
    sysCaptions_editor_expression(28) = "Please add a title to template!"
    sysCaptions_editor_expression(29) = "Please select template"
    sysCaptions_editor_expression(30) = "You can not overwrite basic template!"
    sysCaptions_editor_expression(31) = "Template is saved"
    sysCaptions_editor_expression(32) = "No such template found!"
    
    sysCaptions_editor_expression(33) = "Creating backup"
    
    sysCaptions_editor_expression(37) = "Please select music structure!"
    
    sysCaptions_editor_expression(40) = "Loading template"
    sysCaptions_editor_expression(41) = "Please select commercial template!"
    sysCaptions_editor_expression(42) = "Song collision"
    sysCaptions_editor_expression(43) = "Performer collision"
    
    sysCaptions_editor_expression(44) = "Create automatic ext ID"
    sysCaptions_editor_expression(45) = "Import without preview"
    sysCaptions_editor_expression(46) = "Import playlist"
    
    sysCaptions_editor_expression(48) = "Please check following songs"
    sysCaptions_editor_expression(49) = "Song listing"
    sysCaptions_editor_expression(50) = "Actualize list by deleting from playlist"
   
    sysCaptions_editor_expression(54) = "Select song"
    sysCaptions_editor_expression(55) = "Select jingle"
   
    sysCaptions_editor_expression(60) = "Actualising CLX items"
    
    sysCaptions_editor_expression(65) = "Close groups"
    sysCaptions_editor_expression(66) = "Performer group"
   
    sysCaptions_editor_expression(69) = "*Importálás indítása: %(var1) db hanganyag"
    
    sysCaptions_editor_expression(70) = "%(var1) hanganyagból %(var2) importálva a %(var3) kategóriába"
    sysCaptions_editor_expression(71) = "%(var1) hanganyagból %(var2) importálva"
    sysCaptions_editor_expression(72) = "Válassza ki a naplózni kívánt dal-kategóriát!"
    sysCaptions_editor_expression(73) = "Válassza ki, mely cue adatokat szeretné módositani!"
    sysCaptions_editor_expression(74) = "*Cue pontok módosítása"
    sysCaptions_editor_expression(75) = "*Cue pontok módosítása sikerült!"
    sysCaptions_editor_expression(76) = "*fadeOut igazítása"
    sysCaptions_editor_expression(77) = "*next és fadeout igazítása"
    sysCaptions_editor_expression(78) = "Can't save playlist! Too long title"
    sysCaptions_editor_expression(79) = "*Olvasson be egy mûsort!"
    sysCaptions_editor_expression(80) = "*elhangzások: adásból és elmentett mûsorból"
    
    sysCaptions_editor_expression(81) = "Loading songs"
    sysCaptions_editor_expression(82) = "Loading jingles"
    sysCaptions_editor_expression(83) = "Loading CLX"
    sysCaptions_editor_expression(84) = "Loading Wavs"
    sysCaptions_editor_expression(85) = "Loading Voices"
    
    sysCaptions_editor_expression(86) = "Please select playlist item for start count time from!"
    sysCaptions_editor_expression(87) = "Album/Tr"
    
    sysCaptions_editor_expression(89) = "Please select playlist items for print!"
    sysCaptions_editor_expression(90) = "Save playlist to text file"
    
    sysCaptions_editor_expression(91) = "Please select template"
    sysCaptions_editor_expression(92) = "Template title"
    sysCaptions_editor_expression(93) = "Actualize rotation data"
    sysCaptions_editor_expression(94) = "Create group"
    sysCaptions_editor_expression(95) = "Delete group"
    
    
   
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setLanguageEditor_English: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageEditor_Hungarian()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** MENU hungarian
    '*******************************************************************************
    
    sysCaptions_editor_menu_playlist(0) = "Új mûsorlista" '"Új mûsorlista (kézi)"
    sysCaptions_editor_menu_playlist(1) = "Mûsorlista beolvasása"
    sysCaptions_editor_menu_playlist(2) = "Mentés"
    sysCaptions_editor_menu_playlist(3) = "Mentés új néven"
    sysCaptions_editor_menu_playlist(4) = "Mentés sablonba"
    sysCaptions_editor_menu_playlist(5) = "Mentés ideiglenes mûsorlistába"
    sysCaptions_editor_menu_playlist(6) = "Switch sablonok"
    sysCaptions_editor_menu_playlist(7) = "Új mûsorlista (automatikus)"
    sysCaptions_editor_menu_playlist(8) = "Mûsorlista statisztikák"
    
    sysCaptions_editor_menu_playlist(9) = "Mûsorlista klónozása"
    sysCaptions_editor_menu_playlist(10) = "Több mûsorlista készítése"
    sysCaptions_editor_menu_playlist(11) = "Hanganyagok exportálása"
    sysCaptions_editor_menu_playlist(12) = "Mûsor mentése biztonsági mûsorlistaként"
    
    sysCaptions_editor_menu_templates(0) = "Új mûsorsablon készítése"
    sysCaptions_editor_menu_templates(1) = "Mûsorsablon beolvasása"
    sysCaptions_editor_menu_templates(2) = "Mûsorsablon mentése"
    sysCaptions_editor_menu_templates(4) = "Mûsorsablon szerkesztése"
    
    sysCaptions_editor_menu_import(0) = "Zenei struktúra beolvasása"
    sysCaptions_editor_menu_import(1) = "Dalok importálása meglévõ mûsorból"
    sysCaptions_editor_menu_import(2) = "Dalok importálása külsõ selectorból"
    sysCaptions_editor_menu_import(3) = "Dalok importálása adatbázisba"
    sysCaptions_editor_menu_import(4) = "Ideiglenes mûsorlista importálása"
    sysCaptions_editor_menu_import(5) = "Feltöltött mûsorelemek beolvasása"
    'sysCaptions_editor_menu_import(6) = "Korábbi verziós mûsorlista importálása"
    sysCaptions_editor_menu_import(7) = "Cue adatok importálása"
    sysCaptions_editor_menu_import(8) = "Szignálok és reklámok importálása"
    sysCaptions_editor_menu_import(9) = "Importálás/Exportálás"
    

    sysCaptions_editor_menu_import(10) = "Adatbázis exportálása"
    
    
    sysCaptions_editor_menu_window(1) = "Hanganyagok"
    sysCaptions_editor_menu_window(2) = "Statisztikák"
    sysCaptions_editor_menu_window(3) = "Csere Dalok"
    sysCaptions_editor_menu_window(4) = "Dalok sugárzása"
    sysCaptions_editor_menu_window(5) = "Jegyzet"
    sysCaptions_editor_menu_window(6) = "Segéd mûsorlista töltõ"
    sysCaptions_editor_menu_window(8) = "Segéd mûsor sablon töltõ"
    'sysCaptions_editor_menu_window(9) = "Plusz dalok"

    'sysCaptions_editor_menu_tools(0) = "Beállítások"
    sysCaptions_editor_menu_tools(1) = "Dalok ellenõrzése"
    sysCaptions_editor_menu_tools(2) = "Hanganyagok hosszának ellenõrzése"
    sysCaptions_editor_menu_tools(3) = "Mai játszások ellenõrzése"
    sysCaptions_editor_menu_tools(4) = "Cue pontok ellenõrzése"
    sysCaptions_editor_menu_tools(5) = "Összetett mûsorelemek ellenõrzése"
    sysCaptions_editor_menu_tools(6) = "Fix mûsorelemek ellenõrzése"
    sysCaptions_editor_menu_tools(7) = "Mûsorsablonok karbantartása"
    sysCaptions_editor_menu_tools(8) = "Mûsorlisták: visszaállítási pontok"
    sysCaptions_editor_menu_tools(9) = "Ideiglenes mûsorlisták karbantartása"
    sysCaptions_editor_menu_tools(10) = "Órafordulók ellenõrzése"
    sysCaptions_editor_menu_tools(11) = "Minden lejátszás megállítása"
    'sysCaptions_editor_menu_tools(12) = "Admin"
    sysCaptions_editor_menu_tools(13) = "Elõadók javítása"

    sysCaptions_editor_menu_others(0) = "Napi mûsorlista nyomtatása"
    sysCaptions_editor_menu_others(2) = "Naplózás - reklámok ellenõrzése"
    sysCaptions_editor_menu_others(3) = "Naplózás - dalok elhangzásának ellenõrzése"
    sysCaptions_editor_menu_others(4) = "Top lista"
    
    sysCaptions_editor_menu_others(7) = "Naplózás - bármely tétel"
    sysCaptions_editor_menu_others(8) = "Egyéb"
     
   
    
    
    '*******************************************************************************
    '*** soundsource hungarian
    '*******************************************************************************
    
    
   
    
    
   
    
    '*******************************************************************************
    '*** template settings hungarian
    '*******************************************************************************
    sysCaptions_editor_templatesettings(0) = "Mûsorsablon beállítások"
    
    sysCaptions_editor_templatesettings(1) = "Dalok és szignálok"
    sysCaptions_editor_templatesettings(2) = "Zenei struktúrából"
    sysCaptions_editor_templatesettings(3) = "Saját"
    sysCaptions_editor_templatesettings(4) = "dalok az órában"
    sysCaptions_editor_templatesettings(5) = "dalok hossza"
    sysCaptions_editor_templatesettings(6) = "Zenei struktúra"
    
    sysCaptions_editor_templatesettings(7) = "szignálok"
    sysCaptions_editor_templatesettings(8) = "szignálok hossza"
    sysCaptions_editor_templatesettings(9) = "kiválasztott"
    sysCaptions_editor_templatesettings(10) = "minden óra"
    
    sysCaptions_editor_templatesettings(11) = "Reklámsablon alapján"
    sysCaptions_editor_templatesettings(12) = "Sablon"
    
    sysCaptions_editor_templatesettings(15) = "Dalok elõször"
    sysCaptions_editor_templatesettings(16) = "Szignálok elõször"
    
    sysCaptions_editor_templatesettings(18) = "Dalok és szignálok"
    sysCaptions_editor_templatesettings(19) = "Reklámok"
   
    '*******************************************************************************
    '*** delete from playlist
    '*******************************************************************************

    sysCaptions_editor_deletefromplaylist(0) = "Mûsorelemek törlése"
    sysCaptions_editor_deletefromplaylist(5) = "Minden CLX"
    sysCaptions_editor_deletefromplaylist(6) = "Minden reklámblokk"
    sysCaptions_editor_deletefromplaylist(7) = "Üres reklámblokkok"
    sysCaptions_editor_deletefromplaylist(9) = "Egyéb hanganyagok"
    sysCaptions_editor_deletefromplaylist(10) = "Sablon elemek (O, J, d, s)"
    sysCaptions_editor_deletefromplaylist(11) = "Intervallum"
   
    
    
    '*******************************************************************************
    '*** check clx
    '*******************************************************************************
    sysCaptions_editor_checkclxsettings(0) = "Összetett mûsorelemek ellenõrzése"
    sysCaptions_editor_checkclxsettings(1) = "Mûsorelem lista"
    sysCaptions_editor_checkclxsettings(3) = "Mûsorelemek aktualizálása"
    sysCaptions_editor_checkclxsettings(4) = "Hibás beállítások"
   
    sysCaptions_editor_checkclxsettings(10) = "Amennyiben változtatott a mûsorelemek beállításain (pl. hanganyagot cserélt), ez a funkció aktualizálja a mûsorelemeket." & vbNewLine & "Elvégzi az aktualizálást?"""
    sysCaptions_editor_checkclxsettings(11) = "A mûsorelemeket aktualizáltuk!"
    sysCaptions_editor_checkclxsettings(12) = "Nincs ilyen összetett mûsorelem"
    'sysCaptions_editor_checkclxsettings(13) = "csoport ID=0!!!"
    sysCaptions_editor_checkclxsettings(14) = "Töltse be az ellenõrizni kívánt mûsorsablont vagy napi mûsorlistát"
    'sysCaptions_editor_checkclxsettings(15) = "Ellenõrzés"

    
    
    
   
   
    '*******************************************************************************
    '*** import/export
    '*******************************************************************************
    
    
    '*******************************************************************************
    '*** selection hungarian
    '*******************************************************************************
    sysCaptions_editor_selection(0) = "Automatikus adásszerkesztés"
    sysCaptions_editor_selection(1) = "Válogatás indítása"
    sysCaptions_editor_selection(2) = "Dal preferencia"
    sysCaptions_editor_selection(4) = "Dalok válogatása"
     
    sysCaptions_editor_selection(7) = "A válogatás elkészült."
    sysCaptions_editor_selection(10) = "Legrégebben játszott dal"
    sysCaptions_editor_selection(11) = "Legritkábban játszott dal"
    sysCaptions_editor_selection(12) = "nincs preferencia"
    sysCaptions_editor_selection(13) = "Ha nincs találat"
    sysCaptions_editor_selection(14) = "Választás a kategóriából"
    sysCaptions_editor_selection(15) = "Dal kihagyása"
    sysCaptions_editor_selection(16) = "Szerkesztés naplózása"
    sysCaptions_editor_selection(17) = "Szignálok dalonként"
    sysCaptions_editor_selection(18) = "3-dik kisérlet engedélyezése"
    
    
    sysCaptions_editor_selection(19) = "A mûsor elkészült"
    
    sysCaptions_editor_selection(20) = "[______nap filter"
    sysCaptions_editor_selection(21) = "eltérés elõzõ n."
    sysCaptions_editor_selection(22) = "óra] tegnap: "
    sysCaptions_editor_selection(23) = "[____dal távolság"
    sysCaptions_editor_selection(24) = "óra] utolsó játszás:"
    sysCaptions_editor_selection(25) = "[_elõadó távolság:"
    sysCaptions_editor_selection(26) = "óra] utolsó játszás:"
    sysCaptions_editor_selection(27) = "[elõadó2 távolság:"
    sysCaptions_editor_selection(28) = "[elõadó3 távolság:"
    sysCaptions_editor_selection(29) = "naplózott kategória:"
    sysCaptions_editor_selection(30) = "naplozott valogatas"
    sysCaptions_editor_selection(31) = "Szignálok válogatása"
    
    sysCaptions_editor_selection(32) = "A figyelembe vett elhangzások:"
    sysCaptions_editor_selection(33) = "adás + mûsorlista"
    sysCaptions_editor_selection(34) = "csak mûsorlista"
    sysCaptions_editor_selection(35) = "Viszgált napok száma"
    sysCaptions_editor_selection(36) = "Külsõ selector"
    sysCaptions_editor_selection(37) = "Túlcsordult dalok áthelyezése plusz dalok közé"
    sysCaptions_editor_selection(38) = "Mai játszások ellenõrzése"
    sysCaptions_editor_selection(39) = "A figyelembe vett idõintervallumok:"
    
    sysCaptions_editor_selection(40) = "Zenei struktúra beolvasása"
    sysCaptions_editor_selection(41) = "Egész nap"
    sysCaptions_editor_selection(42) = "Kiválasztom az órákat"
    sysCaptions_editor_selection(43) = "Minden óra"
    sysCaptions_editor_selection(44) = "Törlés"
   
    
    '*******************************************************************************
    '*** common hungarian
    '*******************************************************************************
   
    
   
    'sysCaptions_editor_reservesongs(0) = "Plusz dalok"
    
    sysCaptions_editor_fixstartsettings(0) = "Mûsorelem beállítások"
    'sysCaptions_editor_fixstartsettings(2) = "Ref. hossz"
    sysCaptions_editor_fixstartsettings(3) = "AUT IND"
    sysCaptions_editor_fixstartsettings(4) = "TÖRLÉS"
    sysCaptions_editor_fixstartsettings(5) = "Csoport"
    sysCaptions_editor_fixstartsettings(6) = "Összeállítás"
    sysCaptions_editor_fixstartsettings(7) = "Mûsorvezetõ"
    sysCaptions_editor_fixstartsettings(8) = "Mûsor"
    sysCaptions_editor_fixstartsettings(9) = "Kötelezõ"
    sysCaptions_editor_fixstartsettings(10) = "Voice kategória"
    sysCaptions_editor_fixstartsettings(11) = "Indítás módja"
    
    
    
    
    
    '*******************************************************************************
    '*** import/export database hungarian
    '*******************************************************************************
    sysCaptions_editor_import(0) = "Dalok importálása"
    
    sysCaptions_editor_import(3) = "Összekever"
    
    sysCaptions_editor_import(6) = "Fájl"
    sysCaptions_editor_import(7) = "Fájlok a szerverrõl"
    sysCaptions_editor_import(8) = "Fájlok másolása az export mappáb"
    sysCaptions_editor_import(9) = "Elérési út"
    
    sysCaptions_editor_import(11) = "Export típusa"
    
    sysCaptions_editor_import(14) = "Teaser készítése (ha lét.)"
    
    sysCaptions_editor_import(15) = "Fájl elnevezése:"
    sysCaptions_editor_import(16) = "eredeti cím"
    sysCaptions_editor_import(17) = "egyedi azonosító"
    sysCaptions_editor_import(18) = "sorrend alapján sorszámozva"
    
    sysCaptions_editor_import(19) = "Konvertálás MP3 - ba"
    
    sysCaptions_editor_import(20) = "Teaser el. út"
    sysCaptions_editor_import(21) = "Képek el. út"
    
    sysCaptions_editor_import(30) = "Tagolás"
    sysCaptions_editor_import(31) = "Auto external ID"
    
    sysCaptions_editor_import(32) = "Import mappa beállítása"
    sysCaptions_editor_import(33) = "Saját mappa"
    sysCaptions_editor_import(34) = "Dal attribútumok"
    sysCaptions_editor_import(35) = "Infó"
    sysCaptions_editor_import(36) = "Fit"
    sysCaptions_editor_import(37) = "Fájlnév formázás"
    sysCaptions_editor_import(38) = "elõadó"
    sysCaptions_editor_import(39) = "cím"
    sysCaptions_editor_import(40) = "verzió"
    sysCaptions_editor_import(43) = "extID"
    sysCaptions_editor_import(41) = "Eredeti fájlnév, nincs formázás"
    sysCaptions_editor_import(42) = "ID3 tag használata"
    
    '*******************************************************************************
    '*** statistics
    '*******************************************************************************
    
    ' playlist statistics composition (menu playlist)
    sysCaptions_editor_statistics(30) = "Statisztikák"
    sysCaptions_editor_statistics(32) = "Hanganyagok ellenõrzése"
    sysCaptions_editor_statistics(33) = "CLX elemek ellenõrzése"
    sysCaptions_editor_statistics(34) = "SwitchOut sorrend ellenõrzése"
    
    sysCaptions_editor_statistics(35) = "Mûsor összetétele" 'fraPlaylist
    sysCaptions_editor_statistics(36) = "Zenei összetétel"
    
    sysCaptions_editor_statistics(38) = "%(var1) hanganyag ellenõrizve"
    
    sysCaptions_editor_statistics(39) = "Dal filterek"
    
    sysCaptions_editor_statistics(40) = "Kitöltetlen dal filterek"
    sysCaptions_editor_statistics(41) = "Kitöltetlen dal helyek"
    sysCaptions_editor_statistics(42) = "Kitöltetlen szignál helyek"
    
    
    sysCaptions_editor_statistics(43) = "%(var1) db clx mûsorelem ellenõrizve"
     
    sysCaptions_editor_statistics(44) = "Hiányzó clx hanganyagok"
    
    sysCaptions_editor_statistics(45) = "%(var1) db switchout mûsorelem ellenõrizve"
    sysCaptions_editor_statistics(46) = "Problémás switchOut vezérlések"
    
    sysCaptions_editor_statistics(47) = "%(var1) dal összetétele"
    sysCaptions_editor_statistics(48) = "Egyéb"
    
    sysCaptions_editor_statistics(49) = "Dal/szignál sorrend"
    
    sysCaptions_editor_statistics(50) = "Kitöltetlen szignál helyek"
    
    
    '*******************************************************************************
    '*** statistics hungarian
    '*******************************************************************************
    sysCaptions_editor_statistics(0) = "Játszás"
    sysCaptions_editor_statistics(1) = "Statisztikák"
    sysCaptions_editor_statistics(2) = "Válogatás"
    
    sysCaptions_editor_statistics(3) = "Selector"
    sysCaptions_editor_statistics(4) = "Adásban"
    
    sysCaptions_editor_statistics(7) = "Elhangzások aktualizálása"
    
    sysCaptions_editor_statistics(10) = "Egy dal kiválasztása" 'EGY DAL KIVÁLASZTÁSA"
    sysCaptions_editor_statistics(11) = "További dalok" 'TOVÁBBI DALOK ..."
    sysCaptions_editor_statistics(12) = "Cserél" 'CSERÉL"
    
    sysCaptions_editor_statistics(13) = "stílus: -"
    sysCaptions_editor_statistics(14) = "tempó: -"
    sysCaptions_editor_statistics(15) = "nyelv: -"
    sysCaptions_editor_statistics(16) = "Nap/óra szûrõ: -"
    sysCaptions_editor_statistics(17) = "Dal távolság: "
    sysCaptions_editor_statistics(18) = "Elõadó távolság: "
    sysCaptions_editor_statistics(19) = "Eltérés a tegnapitól: "
    sysCaptions_editor_statistics(20) = "adásban"
    sysCaptions_editor_statistics(21) = "Válasszon ki egy rádiót!" & vbNewLine & "Tipp: olvassa be egy nap mûsorát."
    sysCaptions_editor_statistics(22) = "Word"
    
    '*******************************************************************************
    '*** INTERACTION warning hungarian
    '*******************************************************************************
    'sysCaptions_editor_warning(0) = "Már fut a program!"
    sysCaptions_editor_warning(1) = "Ez a mûsorelem nem törölhetõ!"
    sysCaptions_editor_warning(2) = "A FIX mûsorelem nem törölhetõ!"
    
    sysCaptions_editor_warning(3) = "Nincs alapértelmezett reklám mûsorelem-kategória! Ellenõrizze a CXL kategória beállításokat!"
    sysCaptions_editor_warning(4) = "Hiányzik a reklám dispo!"
    sysCaptions_editor_warning(5) = "A reklámsablon beállításokat tartalmazó fájl nem található!"
    'sysCaptions_editor_warning(6) = "A megadott elérési út nem található"
    sysCaptions_editor_warning(7) = "A mûsorsablon nem található!"
    
    
    sysCaptions_editor_warning(10) = "Elõször mentse el a mûsort!"
    sysCaptions_editor_warning(11) = "Válassza ki, mely adatbázisokat szeretné exportálni!"
    
    sysCaptions_editor_warning(12) = "A mûsort nem lehet elmenteni, mert hibás. Hiányzó órafordulók: "
    sysCaptions_editor_warning(13) = "A mûsorsablont nem lehet elmenteni, mert hibás. Hiányzó órafordulók: "
    sysCaptions_editor_warning(14) = "A mûsorsablon név már foglalt. Válasszon másik nevet!"
    sysCaptions_editor_warning(15) = "Az alap beállításokat tartalmazó mûsorsablon nem található.\nForduljon a rendszeradminisztrátorhoz!"
    sysCaptions_editor_warning(16) = "Hiányzik a sablonok mappa!\nForduljon a rendszeradminisztrátorhoz!"
    sysCaptions_editor_warning(17) = "A reklámsablon beállításokat tartalmazó fájl nem található"
    sysCaptions_editor_warning(18) = "Válassza ki a rádiót!"
    sysCaptions_editor_warning(19) = "A külsõ selector playlist fájlja nem található!"
    sysCaptions_editor_warning(20) = "A programok mappa nem található!"
    sysCaptions_editor_warning(21) = "A mûsorba nem lehet importálni."
    sysCaptions_editor_warning(22) = "Ellenõrizze a cél órákat!"
    sysCaptions_editor_warning(23) = "Ellenõrizze sablon és struktúra beállításokat!"
    sysCaptions_editor_warning(24) = "Válassza ki a mûsorlista dátumát!"
    
    sysCaptions_editor_warning(26) = "Hiányzó óra beállítások a zenei struktúrában"
    
    sysCaptions_editor_warning(27) = "A PlaylistEditor hibás órafordulókat talált és kijavította a hibát\nMentéskor használja a mentés új néven opciót!"
    
    sysCaptions_editor_warning(29) = "Az óra zenei struktúráját törölték a MusicScheduler programban!\nA dal cseréje csak a Kategóriát, a nap szûrõt és a követési távolságokat veszi figyelembe."
    
    
    sysCaptions_editor_warning(32) = "A zenei struktúra a 42NET régebbi verziójában készült.\nTöltse be a struktúrát a MusicScheduler programban és mentse el!"
    sysCaptions_editor_warning(33) = "Nincs még elmentett mûsor!"
    sysCaptions_editor_warning(34) = "A dokumentum használatban van. Zárja be a dokumentumot!"
    sysCaptions_editor_warning(35) = "*Az összeállítás nem változtatható meg, \nmert az összetett mûsorelembõl\nhiányzanak a következõ hanganyagok"
    sysCaptions_editor_warning(36) = "Adja meg a törlendõ mûsorelem típusát"
    
    sysCaptions_editor_warning(37) = "A kiválasztott nap már elmúlt!"
    sysCaptions_editor_warning(38) = "A nap már elmúlt, a mûsorlista nem menthetõ!"
    
    '*******************************************************************************
    '*** INTERACTION question hungarian
    '*******************************************************************************
    sysCaptions_editor_question(0) = "Biztos törli a mûsorszámot?"
    sysCaptions_editor_question(1) = "Biztos kilép a programból?"
    sysCaptions_editor_question(2) = "Aktualizálja az elhangzásokat?" & vbNewLine & "Az opció kiválasztásával látható lesz a dalok és szignálok utolsó sugárzási idõpontja"
    
    sysCaptions_editor_question(3) = "%(var1) néven már létezik sablon. Biztos felül akarja írni?"
    sysCaptions_editor_question(4) = "%(var1) napon már létezik mûsor. Biztos felül akarja írni?"
    sysCaptions_editor_question(5) = "Megállítja a hanganyagok exportját?"
    sysCaptions_editor_question(6) = "Kilépés elõtt menti a mûsort?"
    
    sysCaptions_editor_question(7) = "Kilép a naplóból?"
    
    sysCaptions_editor_question(8) = "Törli a voice felvételt?"
    
    sysCaptions_editor_question(10) = "Biztos törli a voice kategóriát?"
    sysCaptions_editor_question(11) = "Biztos törli a CLX-t?"
    sysCaptions_editor_question(12) = "Biztos törli?"
    sysCaptions_editor_question(13) = ""
    sysCaptions_editor_question(14) = "Valóban törli a mûsorsablont?"
    sysCaptions_editor_question(15) = ""
    sysCaptions_editor_question(16) = ""
    sysCaptions_editor_question(17) = ""
    sysCaptions_editor_question(18) = "Biztos törli a tételt?"
    sysCaptions_editor_question(19) = "Biztos törli az elõadót a dalból?"
    sysCaptions_editor_question(20) = ""
    sysCaptions_editor_question(21) = ""
    sysCaptions_editor_question(22) = ""
    sysCaptions_editor_question(23) = ""
    sysCaptions_editor_question(24) = ""
    sysCaptions_editor_question(25) = "Biztos törli a clx-kategóriát?"
    
    sysCaptions_editor_question(26) = "Biztos törli az elõadó csoportot?"
    sysCaptions_editor_question(27) = "Biztos törli az elõadót a csoportból?"
    sysCaptions_editor_question(28) = "Elindítja az automatikus Next és FadeOut pontok beállítását?"
    sysCaptions_editor_question(29) = "További mûsorlisták készítése %(var1) %(var2) alapján?"
    
    sysCaptions_editor_question(30) = "%(var1) dal hiányzik az adatbázisból,\namelybõl %(var2) darab engedélyezett az automatikus szerkesztésben.\nTöröljük a hiányzó dalok szerkeszthetõségét és elérhetõségét a lejátszóban?"
    sysCaptions_editor_question(31) = "Szerkeszti a %(var1) dal Cue adatait?"
    sysCaptions_editor_question(32) = "Beilleszti a kijelölt mûsorelemeket a következõ tétel után?"
    
    '*******************************************************************************
    '*** INTERACTION info hungarian
    '*******************************************************************************
    sysCaptions_editor_expression(0) = "Mûsor mentése"
    sysCaptions_editor_expression(1) = "Mûsor beolvasása"
    
    sysCaptions_editor_expression(3) = "Szignál kategóriák beolvasása ..."
    sysCaptions_editor_expression(4) = ""
    sysCaptions_editor_expression(5) = "Reklámok beolvasása "
    sysCaptions_editor_expression(6) = "Hírek beolvasása "
    sysCaptions_editor_expression(7) = "CLX idõk beolvasása... "
    sysCaptions_editor_expression(8) = "Zenei struktúra beolvasása ..."
    sysCaptions_editor_expression(9) = "Szignál struktúra beolvasása ..."
    sysCaptions_editor_expression(10) = "Szignál beállítások beolvasása"
    
    sysCaptions_editor_expression(11) = "Elhangzások aktualizálása"
    sysCaptions_editor_expression(12) = "Adatbázis másolása..."
    sysCaptions_editor_expression(13) = "ma kezdés: "
    sysCaptions_editor_expression(14) = "ma vége: "
    sysCaptions_editor_expression(15) = "másolt adatbázis"
    sysCaptions_editor_expression(16) = "elõkészítés: dalok adásban"
    sysCaptions_editor_expression(17) = "elõkészítés: dalok szelekcióban"
    sysCaptions_editor_expression(18) = "elõkészítés: elõadók adásban"
    sysCaptions_editor_expression(19) = "mélység: "
    sysCaptions_editor_expression(20) = "selector utolsó elhangzása: "
    sysCaptions_editor_expression(21) = "adás utolsó elhangzása: "
    sysCaptions_editor_expression(22) = "elõkészítés: elõadók szelekcióban"
    sysCaptions_editor_expression(23) = "elõadók beállítása"
    sysCaptions_editor_expression(24) = "egyéb beállítások"
    sysCaptions_editor_expression(25) = "Reklámok betöltése"
    sysCaptions_editor_expression(26) = "Elhangzások mentése"
    
    sysCaptions_editor_expression(27) = "A mûsor nem lett elmentve, mert csak az aktuálisnál késõbbi órákat szerkeszthet!"
    sysCaptions_editor_expression(28) = "Nevezze el a mûsorsablont"
    sysCaptions_editor_expression(29) = "Válasszon a mûsorsablonok közül"
    sysCaptions_editor_expression(30) = "Az alap sablon nem írható felül!"
    sysCaptions_editor_expression(31) = "A sablon elmentve"
    sysCaptions_editor_expression(32) = "Nincs elmentett sablon ezen a néven!"
    
    sysCaptions_editor_expression(33) = "Biztonsági mentések készítése"
    
    sysCaptions_editor_expression(37) = "Válassza ki a zenei struktúrát!"
    'GetThisLangText(sysCaptions_common_expression(135),"" & )
    
    
    sysCaptions_editor_expression(40) = "Sablon beolvasása"
    sysCaptions_editor_expression(41) = "Válassza ki a reklámsablont!"
    sysCaptions_editor_expression(42) = "Dal ütközés"
    sysCaptions_editor_expression(43) = "Elõadó ütközés"
    
    sysCaptions_editor_expression(44) = "Automatikus ext ID használata"
    sysCaptions_editor_expression(45) = "Azonnali importálás"
    sysCaptions_editor_expression(46) = "Mûsorlista importálása"
     
    sysCaptions_editor_expression(48) = "Ellenõrozze az alábbi hanganyagokat!"
    
    sysCaptions_editor_expression(49) = "Dal lista feltöltése"
    sysCaptions_editor_expression(50) = "Lista aktualizálása dal törlésénél"
   
    sysCaptions_editor_expression(54) = "Dal kiválasztása"
    sysCaptions_editor_expression(55) = "Szignál kiválasztása"
    
    sysCaptions_editor_expression(60) = "CLX mûsorelemek aktualizálása"
    
    sysCaptions_editor_expression(65) = "Csoportok bezárása"
    sysCaptions_editor_expression(66) = "Elõadó csoport" ' sorszám
   
    
    sysCaptions_editor_expression(69) = "Importálás indítása: %(var1) db hanganyag"
    sysCaptions_editor_expression(70) = "%(var1) hanganyagból %(var2) importálva a %(var3) kategóriába"
    sysCaptions_editor_expression(71) = "%(var1) hanganyagból %(var2) importálva"
    sysCaptions_editor_expression(72) = "Válassza ki a naplózni kívánt dal kategóriát!"
    sysCaptions_editor_expression(73) = "Válassza ki, mely cue adatokat szeretné módositani!"
    sysCaptions_editor_expression(74) = "Cue pontok módosítása" ' " & vbNewLine & vbNewLine & "A dal adatbázisból biztonsági másolat készül
    sysCaptions_editor_expression(75) = "Cue pontok módosítása sikerült!"
    sysCaptions_editor_expression(76) = "fadeOut igazítása"
    sysCaptions_editor_expression(77) = "next és fadeout igazítása"
    sysCaptions_editor_expression(78) = "A mûsorlistát nem lehet elmenteni, a tétel címe túl hosszú"
    sysCaptions_editor_expression(79) = "Olvasson be egy mûsort!"
    sysCaptions_editor_expression(80) = "elhangzások: adásból és elmentett mûsorból"
    
    sysCaptions_editor_expression(81) = "Dalok lista feltöltése"
    sysCaptions_editor_expression(82) = "Szignál lista feltöltése"
    sysCaptions_editor_expression(83) = "CLX lista feltöltése"
    sysCaptions_editor_expression(84) = "Wavok lista feltöltése"
    sysCaptions_editor_expression(85) = "Voice lista feltöltése"
    
    sysCaptions_editor_expression(86) = "Válassza ki azt a mûsorelemet, amelytõl szeretné mérni az idõt!"
    sysCaptions_editor_expression(87) = "Album/Tr"
    
    sysCaptions_editor_expression(89) = "Adja meg a listázandó mûsorelemek típusát!"
    sysCaptions_editor_expression(90) = "Mûsorlista mentése fájlba"
    
    sysCaptions_editor_expression(91) = "Válasszon mûsorsablont"
    sysCaptions_editor_expression(92) = "A mûsorsablon megnevezése"
    sysCaptions_editor_expression(93) = "Elhangzások aktualizálása"
    sysCaptions_editor_expression(94) = "Csoport készítése"
    sysCaptions_editor_expression(95) = "Csoport törlése"
    
    
     
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setLanguageEditor_Hungarian: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_Mainform()
On Error GoTo ErrorHandler
    
    With frmMainForm
        .MenuPLaylist.Caption = sysCaptions_common_expression(57)
        .MenuImport.Caption = sysCaptions_editor_menu_import(9)
        .MenuArange_PL_SS.Caption = sysCaptions_common_expression(60)
        
        .MenuWindow.Caption = sysCaptions_common_expression(61)
        .MenuTools.Caption = sysCaptions_common_expression(62) ' "Karbantartás"
        .MenuOthers.Caption = sysCaptions_editor_menu_others(8)
        .MenuTemplates.Caption = sysCaptions_common_expression(166)
        
        .Menu_Playlist_opentemplate.Caption = sysCaptions_editor_menu_playlist(0)
        .Menu_Playlist_open.Caption = sysCaptions_editor_menu_playlist(1)
        .Menu_Playlist_save.Caption = sysCaptions_editor_menu_playlist(2)
        .Menu_Playlist_saveas.Caption = sysCaptions_editor_menu_playlist(3)
        
        .Menu_Playlist_wizard.Caption = sysCaptions_editor_menu_playlist(7)
        .Menu_Playlist_statistics.Caption = sysCaptions_editor_menu_playlist(8)
        
        .Menu_Playlist_Clone.Caption = sysCaptions_editor_menu_playlist(9)
        .Menu_Playlist_MorePlaylistsAtOnce.Caption = sysCaptions_editor_menu_playlist(10)
        
        .Menu_Playlist_saveasBackupPlaylist.Caption = sysCaptions_editor_menu_playlist(12)
        
        .Menu_Templates_open.Caption = sysCaptions_editor_menu_templates(1)
        .Menu_Templates_savetemplate.Caption = sysCaptions_editor_menu_templates(2)
        .Menu_Templates_edit.Caption = sysCaptions_editor_menu_templates(4)
        
        .Menu_Templates_MusicStructures.Caption = sysCaptions_common_expression(68)

         
        .MenuImport_ReadStructures.Caption = sysCaptions_editor_menu_import(0)
        .MenuImport_SongsFromPlaylist.Caption = sysCaptions_editor_menu_import(1)
        .MenuImport_SongsFromOtherSelector.Caption = sysCaptions_editor_menu_import(2)
        .MenuImport_SongsToDatabase.Caption = sysCaptions_editor_menu_import(3)
        
        .MenuImport_CLX.Caption = sysCaptions_editor_menu_import(5)
        .MenuImport_CueSettings.Caption = sysCaptions_editor_menu_import(7)
        .MenuImport_OtherSoundsToDatabase.Caption = sysCaptions_editor_menu_import(8)
        
        .MenuExport_Sound.Caption = sysCaptions_editor_menu_playlist(11)
        .MenuExport_Database.Caption = sysCaptions_editor_menu_import(10)
       
        
       
        
        .MenuArange_PL_SS_1.Caption = sysCaptions_common_expression(72) & " 1"
        .MenuArange_PL_SS_2.Caption = sysCaptions_common_expression(72) & " 2"
        .MenuArange_PL_SS_3.Caption = sysCaptions_common_expression(72) & " 3"
        .MenuArange_PL_SS_4.Caption = sysCaptions_common_expression(72) & " 4"
        .MenuArange_PL_SS_5.Caption = sysCaptions_common_expression(72) & " 5"
 
        .MenuWindow_Playlist.Caption = sysCaptions_common_expression(57)
        .MenuWindow_SoundSource.Caption = sysCaptions_editor_menu_window(1)
        .MenuWindow_Statistics.Caption = sysCaptions_editor_menu_window(2)
        .MenuWindow_PlusSongs.Caption = sysCaptions_editor_menu_window(3)
        .MenuWindow_HighCategories.Caption = sysCaptions_editor_menu_window(4)
        .MenuWindow_Note.Caption = sysCaptions_editor_menu_window(5)
        .MenuWindow_AddToPlaylistHelper.Caption = sysCaptions_editor_menu_window(6)
        .MenuWindow_AddToTemplateHelper.Caption = sysCaptions_editor_menu_window(8)
        .MenuWindow_ReserveSongs.Caption = sysCaptions_common_expression(15)
        
  
        .MenuTools_Settings.Caption = sysCaptions_common_metadata(159)
        .MenuTools_MissingSongs.Caption = sysCaptions_editor_menu_tools(1)
        .MenuTools_CheckLength.Caption = sysCaptions_editor_menu_tools(2)
        .MenuTools_CheckTodayRotation.Caption = sysCaptions_editor_menu_tools(3)
        .MenuTools_CuePoints.Caption = sysCaptions_editor_menu_tools(4)
        .MenuTools_CheckCLX.Caption = sysCaptions_editor_menu_tools(5)
        .MenuTools_CheckFixed.Caption = sysCaptions_editor_menu_tools(6)
        .MenuTools_Templates.Caption = sysCaptions_editor_menu_tools(7)
        .MenuTools_BackupPlalyist.Caption = sysCaptions_editor_menu_tools(8)
        .MenuTools_HourStart.Caption = sysCaptions_editor_menu_tools(10)
        .MenuTools_StopAllSound.Caption = sysCaptions_editor_menu_tools(11)
        .MenuTools_Admin.Caption = "Admin"
        .MenuTools_Performers.Caption = sysCaptions_editor_menu_tools(13)

        .MenuThisPLaylist.Caption = sysCaptions_editor_menu_others(0)
        
        .MenuLog_CheckCommecials.Caption = sysCaptions_editor_menu_others(2)
        .MenuLogCompareAir.Caption = sysCaptions_editor_menu_others(3)
        .MenuTopList.Caption = sysCaptions_editor_menu_others(4)
        .MenuExit.Caption = sysCaptions_common_expression(74) 'sysCaptions_editor_menu_others(6)
        .MenuLogAnyItem.Caption = sysCaptions_editor_menu_others(7)
        
    End With
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_Mainform: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_PlaylistEditor()
On Error GoTo ErrorHandler
    
    With frmPlayListEditor
        .lblEditPlaylistTop.Caption = sysCaptions_common_expression(133)  ' = "SZERKESZTÉS"
        .cmdCopyToClipboard.Caption = sysCaptions_common_expression(132) ' = "Másolás vágólapra"
        .cmdPasteSelected.Caption = sysCaptions_common_expression(84)  '= "Beillesztés"
        .cmdDeleteSelected.Caption = sysCaptions_common_expression(18) ' = "Törlés"
        .cmdGroupSelected.Caption = sysCaptions_common_expression(133) '= "Csoportosítás"
        
        .cmdGroupMake.Caption = sysCaptions_editor_expression(94)  '"Csoport készítése"
        .cmdGroupDelete.Caption = sysCaptions_editor_expression(95) ' "Csoport törlése"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_PlaylistEditor: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_SoundSource()
On Error GoTo ErrorHandler
    
    With frmSoundSource
        ' common
        .sstSoundSource_OtherSettings.TabCaption(1) = sysCaptions_common_metadata(119)
        .sstSoundSource_OtherSettings.TabCaption(2) = sysCaptions_common_browser(4)

        ' songs
        .lblInSoundSource(3).Caption = sysCaptions_common_metadata(234)
        .btnInSoundLabel(7).Caption = sysCaptions_editor_expression(87)
        .btnInSoundLabel(0).Caption = sysCaptions_common_metadata(70)
        If Len(sysCaptions_common_metadata(77)) > 5 Then
          .btnInSoundLabel(1).Caption = Left$(sysCaptions_common_metadata(77), 4) & "."
        Else
          .btnInSoundLabel(1).Caption = sysCaptions_common_metadata(77)
        End If
        .btnInSoundLabel(2).Caption = sysCaptions_common_metadata(76)
        .btnInSoundLabel(3).Caption = sysCaptions_common_metadata(128)
        .btnInSoundLabel(4).Caption = sysCaptions_common_metadata(103)
        .btnInSoundLabel(5).Caption = sysCaptions_common_metadata(118)

        .btnInSoundLabel(8).Caption = sysCaptions_common_metadata(114)
        .btnInSoundLabel(9).Caption = sysCaptions_common_metadata(114)
        .btnInSoundLabel(10).Caption = sysCaptions_common_metadata(114)
    
        
        .chkSongIsCurrent.Caption = sysCaptions_common_metadata(219)
        .lblInSoundSource(1).Caption = sysCaptions_common_metadata(100)
        .lblSongYear.Caption = sysCaptions_common_metadata(89)
        .lblInSoundSource(47).Caption = sysCaptions_common_browser(5) ' hossz
        .lblInSoundSource(46).Caption = sysCaptions_common_metadata(66) ' verzió
        
        .lblInSoundSource(9).Caption = sysCaptions_common_metadata(129) ' kezdés
        .lblInSoundSource(10).Caption = sysCaptions_common_metadata(130) ' vége
        
        .lblInSoundSource(14).Caption = sysCaptions_common_browser(2) ' dalcím
        
        .chkOrder.Caption = sysCaptions_common_expression(117)
        .chkSongIsInDatabase.Caption = sysCaptions_common_metadata(84)
        
        .lblInSoundSource(4).Caption = sysCaptions_common_metadata(209)
        .lblInSoundSource(8).Caption = sysCaptions_common_metadata(120)
        
        .lblInSoundSource(42).Caption = sysCaptions_common_metadata(124)
        .lblInSoundSource(43).Caption = sysCaptions_common_metadata(125)
        
        .lblPicture(0).Caption = sysCaptions_common_metadata(121)
        .lblPicture(1).Caption = sysCaptions_common_metadata(121)
        
        .btnPrintSongs.Caption = sysCaptions_common_metadata(269)
        
        .cmdSearchCuePointsYesNo(0).Caption = sysCaptions_common_expression(7) '= "I"
        .cmdSearchCuePointsYesNo(2).Caption = sysCaptions_common_expression(7)
        .cmdSearchCuePointsYesNo(4).Caption = sysCaptions_common_expression(7)
        .cmdSearchCuePointsYesNo(6).Caption = sysCaptions_common_expression(7)
        .cmdSearchCuePointsYesNo(8).Caption = sysCaptions_common_expression(7)
        .cmdSearchCuePointsYesNo(10).Caption = sysCaptions_common_expression(7)
        
        .cmdSearchCuePointsYesNo(1).Caption = sysCaptions_common_expression(8) '= "N"
        .cmdSearchCuePointsYesNo(3).Caption = sysCaptions_common_expression(8)
        .cmdSearchCuePointsYesNo(5).Caption = sysCaptions_common_expression(8)
        .cmdSearchCuePointsYesNo(7).Caption = sysCaptions_common_expression(8)
        .cmdSearchCuePointsYesNo(9).Caption = sysCaptions_common_expression(8)
        .cmdSearchCuePointsYesNo(11).Caption = sysCaptions_common_expression(8)
        
        ' wavs
        .lblGroups(17).Caption = sysCaptions_common_browser(16)
        .lblInSoundSource(18).Caption = sysCaptions_common_metadata(84)
        .lblInSoundSource(20).Caption = sysCaptions_common_metadata(70) 'sysCaptions_editor_soundsource_common_caption(4)
        .lblInSoundSource(19).Caption = sysCaptions_common_browser(5)
        .lblInSoundSource(21).Caption = sysCaptions_common_expression(114)
        
        'jingles
        .lblInSoundSource(22).Caption = sysCaptions_common_browser(17)
        .lblInSoundSource(23).Caption = sysCaptions_common_metadata(27)
        .lblInSoundSource(25).Caption = sysCaptions_common_metadata(70)
        .lblInSoundSource(0).Caption = sysCaptions_common_metadata(129) & "/" & sysCaptions_common_metadata(130)
        .lblInSoundSource(40).Caption = sysCaptions_common_expression(77)
        .lblSignallabels(2).Caption = sysCaptions_common_browser(22)
        .btnOtherSettings(0).Caption = sysCaptions_common_metadata(159)
        .lblInSoundSource(24).Caption = sysCaptions_common_browser(5)
        
        .chkSignalAutomatic.Caption = sysCaptions_common_metadata(146)
        
        ' clx
        .lblInSoundSource(26).Caption = sysCaptions_common_browser(18)
        .lblInSoundSource(27).Caption = sysCaptions_common_expression(33)
        .lblInSoundSource(28).Caption = sysCaptions_common_browser(5)
        .lblInSoundSource(29).Caption = sysCaptions_common_metadata(70)
        
        
        .lblInSoundSource(39).Caption = sysCaptions_common_expression(77)
        .lblCLXlabels(3).Caption = sysCaptions_common_expression(33)
        .lblCLXlabels(0).Caption = sysCaptions_common_metadata(228)
        
        .btnOtherSettings(1).Caption = sysCaptions_common_metadata(159)
        .btnCLXBeginning.Caption = sysCaptions_common_metadata(165)
        .btnCLXUnderlay.Caption = sysCaptions_common_metadata(166)
        .btnCLXBreaker.Caption = sysCaptions_common_metadata(167)
        .lblCLXlabels(4).Caption = sysCaptions_common_metadata(166)
        .btnCLXEnding.Caption = sysCaptions_common_metadata(168)
    
        ' voice
        .lblInSoundSource(30).Caption = sysCaptions_common_browser(19)
        .lblInSoundSource(31).Caption = sysCaptions_common_metadata(84)
        .chkVoiceByCreated.Caption = sysCaptions_common_browser(21)
        .lblInSoundSource(7).Caption = sysCaptions_common_metadata(267)
        
        .lblInSoundSource(33).Caption = sysCaptions_common_expression(115)
        .lblInSoundSource(32).Caption = sysCaptions_common_browser(5)
        .cmdVoiceFromArchive.Caption = sysCaptions_common_metadata(268)
        .chkVoicePattern.Caption = sysCaptions_common_expression(116)
        .lblInSoundSource(41).Caption = sysCaptions_common_expression(77)
        .btnOtherSettings(2).Caption = sysCaptions_common_metadata(159)
                    
        ' info
        .lblInSoundSource(34).Caption = sysCaptions_common_metadata(61)
        .lblInSoundSource(16).Caption = sysCaptions_common_metadata(115)
        .lblInSoundSource(2).Caption = sysCaptions_common_browser(5)
        '.chkIsBufferZone.Caption = sysCaptions_common_expression(120)
        
        .optInfoIs(0).Caption = sysCaptions_common_expression(121)
        .optInfoIs(1).Caption = sysCaptions_common_expression(122)
        .optInfoIs(2).Caption = sysCaptions_common_expression(131)
        .optInfoIs(3).Caption = sysCaptions_common_expression(149)
        .lblInSoundSource(6).Caption = sysCaptions_common_expression(150)
        
        .optInfoSwitchOutCommand(0).Caption = sysCaptions_common_expression(123)    'record start
        .optInfoSwitchOutCommand(1).Caption = sysCaptions_common_expression(124) 'record end
        
        .optInfoSwitchOutCommand(2).Caption = "(SER) " & sysCaptions_common_expression(125) '"Soros Local start"
        .optInfoSwitchOutCommand(3).Caption = "(SER) " & sysCaptions_common_expression(126) '"Soros Local end"
        
        ' not available from info (info is not played)
        '.optInfoSwitchOutCommand(8).Caption = "(SW) Playlist Local start - MASTER"
        '.optInfoSwitchOutCommand(9).Caption = "(SW) Playlist Local end - MASTER"
        
        .optInfoSwitchOutCommand(4).Caption = "(PS) Playlist Local start - SLAVE"
        .optInfoSwitchOutCommand(5).Caption = "(PS) Playlist Local end - SLAVE"
        
        .optInfoSwitchOutCommand(6).Caption = "(WS) Wall Local start - SLAVE"
        .optInfoSwitchOutCommand(7).Caption = "(WS) Wall Local end - SLAVE"
        
        
    
        
        .lblInSoundSource(17).Caption = "0/200" & sysCaptions_common_expression(120)
        
        
        With .cboSongRole
            .Clear
            .AddItem sysCaptions_common_expression(6): .ItemData(.newIndex) = 0
            .AddItem sysCaptions_common_metadata(1): .ItemData(.newIndex) = 1
            .AddItem sysCaptions_common_metadata(2): .ItemData(.newIndex) = 2
            .AddItem sysCaptions_common_metadata(3): .ItemData(.newIndex) = 3
            .AddItem sysCaptions_common_metadata(4): .ItemData(.newIndex) = 4
            .AddItem sysCaptions_common_metadata(5): .ItemData(.newIndex) = 5
            .AddItem sysCaptions_common_metadata(6): .ItemData(.newIndex) = 6
            .AddItem sysCaptions_common_metadata(7): .ItemData(.newIndex) = 7
            .AddItem sysCaptions_common_metadata(8): .ItemData(.newIndex) = 8
            
            
        End With
        
        With .cboCollab(1)
            .Clear
            .AddItem ""
            .AddItem "&"
            .AddItem "and"
            .AddItem "with"
            .AddItem "feat."
            .AddItem "vs."
            .AddItem "pres."
            
        End With
        
        With .cboCollab(2)
            .Clear
            .AddItem ""
            .AddItem "&"
            .AddItem "and"
            .AddItem "with"
            .AddItem "feat."
            .AddItem "vs."
            .AddItem "pres."
        End With
    
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_SoundSource: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_Statistics()
On Error GoTo ErrorHandler
    
    With frmPlaylistStatistic
        .sstStatistic.TabCaption(0) = sysCaptions_editor_statistics(0)
        .sstStatistic.TabCaption(1) = sysCaptions_editor_statistics(1)
        .sstStatistic.TabCaption(2) = sysCaptions_editor_statistics(2)
        
        .cmdShowSongs.Caption = sysCaptions_common_expression(3)
        .cmdShowPerformers1.Caption = LCase(sysCaptions_common_browser(1))
        .cmdShowPerformers2.Caption = LCase(sysCaptions_common_browser(1)) & "2"
        .lblTableSelector.Caption = sysCaptions_editor_statistics(3)
        .lblTableOnair.Caption = sysCaptions_editor_statistics(4)
        .cmdSelectedPerformer.Caption = LCase(sysCaptions_common_browser(1))
        .cmdSelectedSong.Caption = sysCaptions_common_browser(2)
        .cmdOnAirPerformer.Caption = LCase(sysCaptions_common_browser(1))
        .cmdOnAirSong.Caption = sysCaptions_common_browser(2)
        
        .cmdSetSelectionAirArray.Caption = sysCaptions_editor_statistics(7)
        .cmdTimeBetweenFixed.Caption = LCase(sysCaptions_common_expression(75))
        
        .cmdSelectStart.Caption = UCase(sysCaptions_editor_selection(0))
        .cmdSelectSingleSong.Caption = UCase(sysCaptions_editor_statistics(10))
        .cmdSongsFromCategory.Caption = UCase(sysCaptions_editor_statistics(11))
        .cmdChangeSong.Caption = UCase(sysCaptions_editor_statistics(12))
        
        .chkLogSelection.Caption = sysCaptions_editor_selection(30)
        
        .lblStatisticsJingles.Caption = sysCaptions_editor_statistics(20) ' adásban
        
        .cmdOnairSignal.Caption = sysCaptions_common_metadata(27) ' "Jingle"
        .cmdOnairToFile.Caption = sysCaptions_editor_statistics(22) ' "Word"
        
        .lblInList.Caption = sysCaptions_common_metadata(267) ' listában
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_Statistics: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_SelectionArrays()
On Error GoTo ErrorHandler
    
    With frmSelectionArrays
        .Caption = sysCaptions_editor_expression(93)
        .lblLookupRange.Caption = sysCaptions_editor_selection(32)
        .optArrayValuesFrom(0).Caption = sysCaptions_editor_selection(33)
        .optArrayValuesFrom(1).Caption = sysCaptions_editor_selection(34)
        .lblLookupFromTo1.Caption = sysCaptions_editor_selection(35)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_SelectionArrays: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_ImportSongsToPlaylist()
On Error GoTo ErrorHandler
    
    With frmImportSongs
        .Caption = sysCaptions_editor_import(0) ' "Dalok importálása"
        .fraSettings.Caption = sysCaptions_common_metadata(159) '"Beállítások"
        
        .btnSelectAll.Caption = sysCaptions_editor_selection(43)
        .btnUnselectAll.Caption = sysCaptions_editor_selection(44)
        
        .cmdImportSongs.Caption = sysCaptions_common_expression(59) '"Importálás"
        .btnShuffleHour.Caption = sysCaptions_editor_import(3) '"Összekever"
        .OKButton.Caption = sysCaptions_common_expression(74)
        
        .cmdImportSmall.Caption = sysCaptions_common_expression(59) '"Importálás"
        
        .cmdStopImport.Caption = sysCaptions_common_expression(74)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_ImportSongsToPlaylist: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_ExportPlaylist()
On Error GoTo ErrorHandler
    
    With frmExportPlaylist
        .Caption = sysCaptions_editor_menu_playlist(11)
        .fraSettings.Caption = sysCaptions_common_metadata(159) '"Beállítások"
        
        .btnSelectAll.Caption = "A"
        .btnUnselectAll.Caption = "D"
        
        .lblSelectAll.Caption = sysCaptions_editor_selection(43)
        .lblClearAll.Caption = sysCaptions_editor_selection(44)
        
        .cmdExportPlaylist.Caption = sysCaptions_common_expression(80) '"Exportálás"
        .OKButton.Caption = sysCaptions_common_expression(74) '"Kilép"
        
        
        
        
        
        .chkSongs.Caption = sysCaptions_common_expression(30) & "(D)" ' "Songs (D)"
        .chkJingles.Caption = sysCaptions_common_expression(31) & " (S)"
        .chkMp3.Caption = sysCaptions_common_expression(32) & " (M)" ' "Wavs/mp3's (M)"
        
        .optFilesFrom(0).Caption = sysCaptions_editor_import(7) '"Fájlok a szerverrõl"
        .optFilesFrom(1).Caption = sysCaptions_editor_import(8) '"Fájlok másolása az export mappába"
        .lblPathInScript.Caption = sysCaptions_editor_import(9) 'Playlist path
        
        .lblExportPath.Caption = sysCaptions_common_metadata(266) ' "Export mappa"
        .lblExportType.Caption = sysCaptions_editor_import(11) ' "Export típusa"
        
        .lblSource.Caption = LCase(sysCaptions_common_metadata(264)) & ": " 'sysCaptions_editor_import(12) 'forrás:
        .lblView.Caption = LCase(sysCaptions_common_expression(60)) & ": " 'sysCaptions_editor_import(13) 'nézet:
        
        .cmdSoundsFromPlaylist.Caption = "Playlist" ' "Playlist/SBrowser"
        .cmdSoundsFromBrowser.Caption = "SBrowser"
        
        .cmdListViewPlaylist.Caption = sysCaptions_common_expression(57) '"Playlist"
        .cmdListViewFile.Caption = sysCaptions_editor_import(6)
        
        .chkCreateTeaser.Caption = sysCaptions_editor_import(14)   'Teaser készítése
        
        .lblNameFileBy.Caption = sysCaptions_editor_import(15)     ' Fájl elnevezése:
        .optFileName(0).Caption = sysCaptions_editor_import(16)    'eredeti cím
        .optFileName(1).Caption = sysCaptions_editor_import(17)    'egyedi azonosító
        .optFileName(2).Caption = sysCaptions_editor_import(18)    'sorszám sorrend alapján
        
        .chkConvertoMp3.Caption = sysCaptions_editor_import(19)   'Konvertálás mp3-ba
        
        .lblTeaserPathInScript.Caption = sysCaptions_editor_import(20) ' Teaserek el. út
        .lblPicturePathInScript.Caption = sysCaptions_editor_import(21)    ' Képek el. út
        
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_ExportPlaylist: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_ImportSongsToDatabase()
On Error GoTo ErrorHandler
    
    With frmImportSongsToDatabase
        .fraSettings.Caption = sysCaptions_common_metadata(159)
        .optImportType(2).Caption = sysCaptions_editor_import(33)
        .fraCategorySettings.Caption = sysCaptions_editor_import(34)
        
        .lblImportSong(0).Caption = sysCaptions_common_metadata(89)
        .lblImportSong(1).Caption = sysCaptions_common_metadata(96)
        .lblImportSong(2).Caption = sysCaptions_common_browser(2)
        .lblImportSong(3).Caption = sysCaptions_editor_import(36)
        .lblImportSong(4).Caption = sysCaptions_common_metadata(66)
        .lblImportSong(5).Caption = sysCaptions_editor_import(35)
        
         '.lblImportSong(7).Caption = sysCaptions_editor_import(36)
        
        .btnInSoundLabel(0).Caption = sysCaptions_common_metadata(70)
        .btnInSoundLabel(1).Caption = sysCaptions_common_metadata(77)
        .btnInSoundLabel(2).Caption = sysCaptions_common_metadata(76)
        .btnInSoundLabel(3).Caption = sysCaptions_common_metadata(128)
        .btnInSoundLabel(4).Caption = sysCaptions_common_metadata(103)
        .btnInSoundLabel(5).Caption = sysCaptions_common_metadata(118)
        .btnInSoundLabel(6).Caption = sysCaptions_common_metadata(95)
        .btnInSoundLabel(7).Caption = sysCaptions_common_metadata(101)
        
        .chkSongIsCurrent.Caption = sysCaptions_common_metadata(219)
        
        '.optFormatFile(0).Caption = sysCaptions_editor_import(41)
        '.optFormatFile(1).Caption = sysCaptions_editor_import(37)
        '.optFormatFile(2).Caption = sysCaptions_editor_import(42))
        
        .lblFormatting(0).Caption = sysCaptions_editor_import(38)
        .lblFormatting(1).Caption = sysCaptions_editor_import(39)
        .lblFormatting(2).Caption = sysCaptions_editor_import(40)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_ImportSongsToDatabase: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_StartSelection()
On Error GoTo ErrorHandler
    
    With frmStartSelection
        .Caption = sysCaptions_editor_selection(0)
        
        
        .CancelButton.Caption = sysCaptions_common_expression(43)
        .cmdSettings.Caption = UCase(sysCaptions_common_expression(77))
        .lblStartSelection.Caption = sysCaptions_editor_selection(1)
        
        .fraSelectionPreference.Caption = sysCaptions_editor_selection(2)
        .optSelectionPreferenceMode(0).Caption = sysCaptions_editor_selection(10)
        .optSelectionPreferenceMode(1).Caption = sysCaptions_editor_selection(11)
        .optSelectionPreferenceMode(2).Caption = sysCaptions_editor_selection(12)
        
        .fraSelectionNoMatch.Caption = sysCaptions_editor_selection(13)
        .optSelectionOnNoMatch(0).Caption = sysCaptions_editor_selection(15)
        .optSelectionOnNoMatch(1).Caption = sysCaptions_editor_selection(14)
        
        .chkForceThirdTry.Caption = sysCaptions_editor_selection(18)
        
        .fraSelectionLog.Caption = sysCaptions_editor_selection(16)
        .chkLogSelection.Caption = sysCaptions_editor_selection(16)
        .lblLoggedCategory.Caption = sysCaptions_common_metadata(71)
        
        .chkAutomaticSignals.Caption = sysCaptions_editor_selection(31)
        .lblJingleFreq.Caption = sysCaptions_editor_selection(17)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_StartSelection: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_LoadMusicStructures()
On Error GoTo ErrorHandler
    
    With frmLoadStructure
        .Caption = sysCaptions_editor_selection(40)
        .CancelButton.Caption = sysCaptions_common_expression(43)
        
        .optSelectedHours(0).Caption = sysCaptions_editor_selection(41)
        .optSelectedHours(1).Caption = sysCaptions_editor_selection(42)
        .btnAllHours.Caption = sysCaptions_editor_selection(43)
        .btnNoHours.Caption = sysCaptions_editor_selection(44)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_LoadMusicStructures: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsTemplatesNew()
On Error GoTo ErrorHandler
    
    With frmTemplateCreateNew
        .Caption = sysCaptions_editor_templatesettings(20)
        .lblCreateTemplate.Caption = sysCaptions_editor_templatesettings(21)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsTemplatesNew: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsTemplates()
On Error GoTo ErrorHandler
    
    With frmTemplateWizard
        .Caption = sysCaptions_editor_templatesettings(0)
        
        ' songs
        .fraSongs.Caption = sysCaptions_editor_templatesettings(1)
        .optSongFiltersFrom(0).Caption = sysCaptions_editor_templatesettings(2)
        .optSongFiltersFrom(1).Caption = sysCaptions_editor_templatesettings(3)
        .lblNrOfSongs.Caption = sysCaptions_editor_templatesettings(4)
        .lblLengthOfSongs.Caption = sysCaptions_editor_templatesettings(5)
        .lblMusicStructure.Caption = sysCaptions_editor_templatesettings(6)
        .lblJinglesFreq(0).Caption = sysCaptions_editor_templatesettings(7)
        .lblJinglesFreq(1).Caption = sysCaptions_editor_templatesettings(17)
        .lblLengthOfJingles.Caption = sysCaptions_editor_templatesettings(8)
        
        .optSongHourGlobal(0).Caption = sysCaptions_editor_templatesettings(9)
        .optSongHourGlobal(1).Caption = sysCaptions_editor_templatesettings(10)
        
        ' commercials
        .optCommercialsCLXFrom(0).Caption = sysCaptions_editor_templatesettings(11)
        .optCommercialsCLXFrom(1).Caption = sysCaptions_editor_templatesettings(3)
        .lblCommercialStructure.Caption = sysCaptions_editor_templatesettings(12)
        
        .btnAddCommercialTime.Caption = UCase(sysCaptions_common_expression(97))
        .btnClearCommercialTime.Caption = sysCaptions_common_expression(18)
        
        .optSongsWhichFirst(0).Caption = sysCaptions_editor_templatesettings(15)
        .optSongsWhichFirst(1).Caption = sysCaptions_editor_templatesettings(16)
        
        .btnSelectedFlag(0).Caption = sysCaptions_editor_templatesettings(18)
        .btnSelectedFlag(1).Caption = sysCaptions_editor_templatesettings(19)
        
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsTemplates: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_DeleteFromPlaylist()
On Error GoTo ErrorHandler
    
    With frmDeleteFromPlaylist
        .Caption = sysCaptions_editor_deletefromplaylist(0)
        
        
        .chkDelSongs.Caption = sysCaptions_common_expression(30) & "(D)"
        .chkDelMp3.Caption = sysCaptions_common_expression(32) & " (M)"
        .chkDelSignals.Caption = sysCaptions_common_expression(31) & " (S)"
        .chkDelComplex.Caption = sysCaptions_common_expression(33) & " (C)"
        .optDelClx(0).Caption = sysCaptions_editor_deletefromplaylist(5)
        .optDelClx(1).Caption = sysCaptions_editor_deletefromplaylist(6)
        .optDelClx(2).Caption = sysCaptions_editor_deletefromplaylist(7)
        .chkDelVoice.Caption = sysCaptions_common_expression(34) & " (V)"
        .chkDelElse.Caption = sysCaptions_editor_deletefromplaylist(9)
        .chkSongCategories.Caption = sysCaptions_editor_deletefromplaylist(10)
        
        .lblBetween(0).Caption = sysCaptions_editor_deletefromplaylist(11)
       
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_DeleteFromPlaylist: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_CheckTodaysRotation()
On Error GoTo ErrorHandler
    
    With frmCheckTodayRotation
        .Caption = sysCaptions_editor_selection(38) ' "Todays rotation"
        .lblTitle.Caption = sysCaptions_editor_selection(39) ' "Hook intervals:"
        .lblSong.Caption = sysCaptions_common_metadata(26) ' "Song"
        .lblPerformer.Caption = sysCaptions_common_browser(1) ' "Performer"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_DeleteFromPlaylist: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_LogSelectedPlaylist()
On Error GoTo ErrorHandler
    
    With frmLogSelectingPlaylist
        .Caption = sysCaptions_editor_expression(90) 'sysCaptions_editor_expression(88) '"Mûsorlista: mûsorelemek kiválasztása"
        .CancelButton.Caption = sysCaptions_common_expression(43)

        .btnSelectAll.Caption = sysCaptions_common_expression(48)
        .btnClearAll.Caption = sysCaptions_common_expression(49)

        .chkLogSongs.Caption = sysCaptions_common_expression(30) & " (D)"
        .chkLogMp3.Caption = sysCaptions_common_expression(32) & " (M)"
        .chkLogSignals.Caption = sysCaptions_common_expression(31) & " (S)"
        .chkLogComplex.Caption = sysCaptions_common_expression(33) & " (C)"
        .chkLogVoice.Caption = sysCaptions_common_expression(34) & " (V)"
        .chkLogInfo.Caption = "Info (I)"

        .lblBetween(0).Caption = sysCaptions_editor_deletefromplaylist(11)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_LogSelectedPlaylist: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_PlaylistWizard()
On Error GoTo ErrorHandler
    
    With frmPlaylistWizard
        .Caption = sysCaptions_editor_menu_playlist(7)
        .fraWeekTemplate.Caption = sysCaptions_common_expression(58)
        .fraWeekMusicStructure.Caption = sysCaptions_editor_templatesettings(6)
        
        .optMusicStructureFrom(0).Caption = "MusicScheduler"
        .optMusicStructureFrom(1).Caption = sysCaptions_editor_selection(36)
        
        ' selection arrays
        '.Caption = sysCaptions_editor_expression(93)
        .fraSelectionArrays.Caption = sysCaptions_editor_selection(32)
        .optArrayValuesFrom(0).Caption = sysCaptions_editor_selection(33)
        .optArrayValuesFrom(1).Caption = sysCaptions_editor_selection(34)
        .lblLookupFromTo1.Caption = sysCaptions_editor_selection(35)
        
        ' musicscheduler
        .fraSelectionPreference.Caption = sysCaptions_editor_selection(2)
        .optSelectionPreferenceMode(0).Caption = sysCaptions_editor_selection(10)
        .optSelectionPreferenceMode(1).Caption = sysCaptions_editor_selection(11)
        .optSelectionPreferenceMode(2).Caption = sysCaptions_editor_selection(12)
        
        .fraSelectionNoMatch.Caption = sysCaptions_editor_selection(13)
        .optSelectionOnNoMatch(0).Caption = sysCaptions_editor_selection(15)
        .optSelectionOnNoMatch(1).Caption = sysCaptions_editor_selection(14)
        
        .chkForceThirdTry.Caption = sysCaptions_editor_selection(18)
        
        .fraSelectionLog.Caption = sysCaptions_editor_selection(16)
        .chkLogSelection.Caption = sysCaptions_editor_selection(16)
        .lblLoggedCategory.Caption = sysCaptions_common_metadata(70) 'sysCaptions_editor_start_selection(13)
        
        '.chkAutomaticSignals.Caption = sysCaptions_editor_selection(31)
        '.lblJingleFreq.Caption = sysCaptions_editor_selection(17)
        
        .btnAllHours.Caption = sysCaptions_editor_selection(43)
        .btnNoHours.Caption = sysCaptions_editor_selection(44)
        
        ' external selector
        .chkUseAutomaticExtID.Caption = sysCaptions_editor_expression(44)
        .chkAutomaticImport.Caption = sysCaptions_editor_expression(45)
        
        .chkAutoTrimOverflowed.Caption = sysCaptions_editor_selection(37)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_PlaylistWizard: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_PlaylistWizard_ClonePlaylist()
On Error GoTo ErrorHandler
    
    With frmPlaylistWizard_ClonePlaylist
        .Caption = sysCaptions_editor_menu_playlist(9)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_PlaylistWizard_ClonePlaylist: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_ImportFromOtherSelectorMenu()
10    On Error GoTo ErrorHandler
          
20        With frmImportFromOtherSelectorMenu
30            .Caption = sysCaptions_editor_menu_import(2)
40            .chkUseAutomaticExtID.Caption = sysCaptions_editor_expression(44)
50            .chkAutomaticImport.Caption = sysCaptions_editor_expression(45)
              
              
60        End With

ExitFromSub:
70        Exit Sub
ErrorHandler:
80        Call ErrorLogWrite("ERR", "setCaptionsEditor_ImportFromOtherSelectorMenu: " & Err.Description & " " & Erl)
90        Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_ExportDatabase()
On Error GoTo ErrorHandler
    
    With frmExportDatabase
        .Caption = sysCaptions_editor_menu_import(10)
        .CancelButton.Caption = sysCaptions_common_expression(43)
        
        .chkExportSongsDatabase.Caption = sysCaptions_common_expression(30)
        .chkExportJinglesDatabase.Caption = sysCaptions_common_expression(31)
        .chkAutoUserID.Caption = sysCaptions_editor_import(31)
        .lblDelimiter.Caption = sysCaptions_editor_import(30)
        
        With .cboDelimiter
            .Clear
            .AddItem ","
            .AddItem ";"
            .AddItem "[tab]"
            .ListIndex = 0
        End With
        
        '.optSelectedHours(0).Caption = sysCaptions_editor_selection(41)
        '.optSelectedHours(1).Caption = sysCaptions_editor_selection(42)
        '.btnAllHours.Caption = sysCaptions_editor_selection(43)
        '.btnNoHours.Caption = sysCaptions_editor_selection(44)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_ExportDatabase: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_FixStartSettings()
On Error GoTo ErrorHandler
    
    With frmFixStartEnd
        .Caption = sysCaptions_editor_fixstartsettings(0)    '"Mûsorelem beállítások"
        
        .lblPlayTime.Caption = sysCaptions_common_browser(6) '"Idõpont"
        .lblCLXlength.Caption = sysCaptions_common_metadata(228) 'sysCaptions_editor_fixstartsettings(2) '"Referencia hossz"
        .cmdFixSettings(3).Caption = sysCaptions_editor_fixstartsettings(3)  '"AUT IND"
        .cmdFixSettings(2).Caption = sysCaptions_editor_fixstartsettings(4)  '"TÖRLÉS"
        
        .lblBlockCLXGroup.Caption = sysCaptions_editor_fixstartsettings(5)  'Csoport
        .lblBlockCLXComp.Caption = sysCaptions_editor_fixstartsettings(6)  'Összeállítás
        .lblAnouncer.Caption = sysCaptions_editor_fixstartsettings(7)   'Mûsorvezetõ
        .lblShow.Caption = sysCaptions_editor_fixstartsettings(8)   'Mûsor
        
        .chkMustPlay.Caption = sysCaptions_editor_fixstartsettings(9) ' must play
        
        .lblVoiceGroup.Caption = sysCaptions_editor_fixstartsettings(10)   'Voice csoport
        
        .lblStartMode.Caption = sysCaptions_editor_fixstartsettings(11)  '  start mode
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_FixStartSettings: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_PlusSongs()
On Error GoTo ErrorHandler
    
    With frmPlusSongs
        .Caption = sysCaptions_editor_menu_window(3)
        .ToolbarTextSelector.ButtonCaption(1) = UCase(Left$(sysCaptions_common_metadata(70), 5))
        .ToolbarTextSelector.ButtonCaption(2) = UCase(Left$(sysCaptions_common_metadata(77), 5))
        .ToolbarTextSelector.ButtonCaption(3) = UCase(Left$(sysCaptions_common_metadata(76), 5))
        .ToolbarTextSelector.ButtonCaption(4) = UCase(Left$(sysCaptions_common_metadata(128), 5))
        
        .OKButton.Caption = sysCaptions_editor_statistics(12)
        .chkRefreshOnDelete.Caption = sysCaptions_editor_expression(50)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_PlusSongs: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsEditor_PlaylistStatisticsComposition()
On Error GoTo ErrorHandler
    
    With frmStatistics
        .Caption = sysCaptions_editor_statistics(30) '"Statisztikák"
        .fraCheckItems.Caption = sysCaptions_common_expression(138) '"Ellenõrzés"
        .chkCheckSoundFiles.Caption = sysCaptions_editor_statistics(32) '"Hanganyag ellenõrzése"
        .chkCheckCLXItems.Caption = sysCaptions_editor_statistics(33) ' "CLX elemek ellenõrzése"
        .chkCheckSwitchOutOrder.Caption = sysCaptions_editor_statistics(34)  '"SwitchOut sorrend ellenõrzése"
        
        .fraPlaylistComposition.Caption = sysCaptions_editor_statistics(35) '"Mûsor összetétele"
        .chkShowCatStatistics.Caption = sysCaptions_editor_statistics(36) '"Zenei összetétel"
        
        .chkCheckJingleFreq.Caption = sysCaptions_editor_statistics(49) 'Dal/szignál sorrend
        
        .OKButton.Caption = sysCaptions_common_expression(138)
        .CancelButton.Caption = sysCaptions_common_expression(47)
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsEditor_PlaylistStatisticsComposition: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_PlaylistEditor()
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
                Case "edi_mpl"
                    If thisID <= UBound(sysCaptions_editor_menu_playlist) Then sysCaptions_editor_menu_playlist(thisID) = xmlLanguageArray_Text(i)
                Case "edi_mte"
                    If thisID <= UBound(sysCaptions_editor_menu_templates) Then sysCaptions_editor_menu_templates(thisID) = xmlLanguageArray_Text(i)
                Case "edi_mim"
                    If thisID <= UBound(sysCaptions_editor_menu_import) Then sysCaptions_editor_menu_import(thisID) = xmlLanguageArray_Text(i)
                Case "edi_mwi"
                    If thisID <= UBound(sysCaptions_editor_menu_window) Then sysCaptions_editor_menu_window(thisID) = xmlLanguageArray_Text(i)
                Case "edi_mto"
                    If thisID <= UBound(sysCaptions_editor_menu_others) Then sysCaptions_editor_menu_others(thisID) = xmlLanguageArray_Text(i)
                Case "edi_mot"
                    If thisID <= UBound(sysCaptions_editor_menu_others) Then sysCaptions_editor_menu_others(thisID) = xmlLanguageArray_Text(i)
                Case "edi_tpl"
                    If thisID <= UBound(sysCaptions_editor_templatesettings) Then sysCaptions_editor_templatesettings(thisID) = xmlLanguageArray_Text(i)
                Case "edi_clx"
                    If thisID <= UBound(sysCaptions_editor_checkclxsettings) Then sysCaptions_editor_checkclxsettings(thisID) = xmlLanguageArray_Text(i)
            
                Case "edi_del"
                    If thisID <= UBound(sysCaptions_editor_deletefromplaylist) Then sysCaptions_editor_deletefromplaylist(thisID) = xmlLanguageArray_Text(i)
                Case "edi_res"
                    If thisID <= UBound(sysCaptions_editor_reservesongs) Then sysCaptions_editor_reservesongs(thisID) = xmlLanguageArray_Text(i)
                Case "edi_fix"
                    If thisID <= UBound(sysCaptions_editor_fixstartsettings) Then sysCaptions_editor_fixstartsettings(thisID) = xmlLanguageArray_Text(i)
                
                Case "edi_imp"
                    If thisID <= UBound(sysCaptions_editor_import) Then sysCaptions_editor_import(thisID) = xmlLanguageArray_Text(i)
                Case "edi_sta"
                    If thisID <= UBound(sysCaptions_editor_statistics) Then sysCaptions_editor_statistics(thisID) = xmlLanguageArray_Text(i)
                Case "edi_sel"
                    If thisID <= UBound(sysCaptions_editor_selection) Then sysCaptions_editor_selection(thisID) = xmlLanguageArray_Text(i)
                
                Case "edi_wrn"
                    If thisID <= UBound(sysCaptions_editor_warning) Then sysCaptions_editor_warning(thisID) = xmlLanguageArray_Text(i)
                Case "edi_qst"
                    If thisID <= UBound(sysCaptions_editor_question) Then sysCaptions_editor_question(thisID) = xmlLanguageArray_Text(i)
                Case "edi_clx"
                    If thisID <= UBound(sysCaptions_editor_expression) Then sysCaptions_editor_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_PlaylistEditor: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
