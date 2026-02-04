Attribute VB_Name = "modCommon_Internationalisation_MetaData"
Option Explicit

Public sysCaptions_common_metadata(300) As String


Public Sub setLanguageMetadata_English()
On Error GoTo ErrorHandler
    
    ' role cbo
    sysCaptions_common_metadata(0) = sysCaptions_common_expression(6)
    sysCaptions_common_metadata(1) = "Male perfomer"
    sysCaptions_common_metadata(2) = "Female performer"
    sysCaptions_common_metadata(3) = "Duet"
    sysCaptions_common_metadata(4) = "Group"
    sysCaptions_common_metadata(5) = "Instrumental"
    
    sysCaptions_common_metadata(6) = "Acapella"
    sysCaptions_common_metadata(7) = "Mixed chorus"
    sysCaptions_common_metadata(8) = "Piano"
    
    sysCaptions_common_metadata(20) = "Title"
    sysCaptions_common_metadata(21) = "ID"
    sysCaptions_common_metadata(22) = "Sound type"
    sysCaptions_common_metadata(23) = "State"
    sysCaptions_common_metadata(24) = "Created"
    sysCaptions_common_metadata(25) = "Modified"
    
    sysCaptions_common_metadata(26) = "Song"
    sysCaptions_common_metadata(27) = "Jingle"
    sysCaptions_common_metadata(28) = "CLX"
    sysCaptions_common_metadata(29) = "Voice"
    sysCaptions_common_metadata(30) = "Commercials"
    
    sysCaptions_common_metadata(31) = "Basic data"
    sysCaptions_common_metadata(32) = "Properties"
    sysCaptions_common_metadata(33) = "Content"
    sysCaptions_common_metadata(34) = "SCS"
    sysCaptions_common_metadata(35) = "Production"
    sysCaptions_common_metadata(36) = "On air"
    sysCaptions_common_metadata(37) = "Connection"
    sysCaptions_common_metadata(38) = "Remark"
    sysCaptions_common_metadata(39) = "Categories"
    
    sysCaptions_common_metadata(40) = "Cue points"
    sysCaptions_common_metadata(41) = "Trash"
    
    sysCaptions_common_metadata(42) = "Properties of song"
    sysCaptions_common_metadata(43) = "Properties of jingle"
    sysCaptions_common_metadata(44) = "Properties of compilation"
    sysCaptions_common_metadata(45) = "SCS - (Staff, Cast, Speakers)"
    sysCaptions_common_metadata(46) = "Search"
    sysCaptions_common_metadata(47) = "Search"
    sysCaptions_common_metadata(49) = "Check"
    
    sysCaptions_common_metadata(50) = "New song"
    sysCaptions_common_metadata(51) = "New jingle"
    sysCaptions_common_metadata(52) = "New CLX"
    sysCaptions_common_metadata(53) = "New voice"
    sysCaptions_common_metadata(54) = "New commercial"
    
    sysCaptions_common_metadata(55) = "Change"
    sysCaptions_common_metadata(56) = "Cancel"
    sysCaptions_common_metadata(57) = "Edit"
    sysCaptions_common_metadata(58) = "Save"
    sysCaptions_common_metadata(59) = "Delete"
    sysCaptions_common_metadata(60) = "Modify"
    
    sysCaptions_common_metadata(61) = "Title"
    sysCaptions_common_metadata(62) = "Transl. title"
    sysCaptions_common_metadata(63) = "Altern. title"
    sysCaptions_common_metadata(64) = "Item title"
    sysCaptions_common_metadata(65) = "Classification"
    sysCaptions_common_metadata(66) = "Version"
    sysCaptions_common_metadata(67) = "External ID"
    sysCaptions_common_metadata(68) = "Opus Nr"
    sysCaptions_common_metadata(69) = "Radio station"
    
    sysCaptions_common_metadata(70) = "Category"
    sysCaptions_common_metadata(71) = "Song category"
    sysCaptions_common_metadata(72) = "Jingle category"
    sysCaptions_common_metadata(73) = "CLX category"
    sysCaptions_common_metadata(74) = "Voice category"
    sysCaptions_common_metadata(75) = "Genre"
    sysCaptions_common_metadata(76) = "Style"
    sysCaptions_common_metadata(77) = "Language"
    sysCaptions_common_metadata(78) = "Origin"
    sysCaptions_common_metadata(79) = "Ages"
    
    sysCaptions_common_metadata(80) = "Mttv 83. §"
    sysCaptions_common_metadata(81) = "Community med."
    sysCaptions_common_metadata(82) = "Own production"
    sysCaptions_common_metadata(83) = "Show type"
    
    sysCaptions_common_metadata(84) = "Sound"
    sysCaptions_common_metadata(85) = "Length"
    sysCaptions_common_metadata(86) = "File length"
    sysCaptions_common_metadata(87) = "Format"
    sysCaptions_common_metadata(88) = "File path"
    sysCaptions_common_metadata(89) = "Year"
    
    sysCaptions_common_metadata(90) = "Original"
    sysCaptions_common_metadata(91) = "Version"
    sysCaptions_common_metadata(92) = "Mix"
    sysCaptions_common_metadata(93) = "Domestic"
    sysCaptions_common_metadata(94) = "Foreign"
    
    sysCaptions_common_metadata(95) = "Performer 1"
    sysCaptions_common_metadata(96) = "Performer 2"
    sysCaptions_common_metadata(97) = "Performer 3"
    sysCaptions_common_metadata(98) = "Additional"
    sysCaptions_common_metadata(99) = "performers"
    
    sysCaptions_common_metadata(100) = "Perform. mode"
    
    sysCaptions_common_metadata(101) = "Album"
    sysCaptions_common_metadata(102) = "Track Nr"
    sysCaptions_common_metadata(103) = "Publisher"
    sysCaptions_common_metadata(104) = "Author 1"
    sysCaptions_common_metadata(105) = "Author 2"
    sysCaptions_common_metadata(106) = "Author 3"
    sysCaptions_common_metadata(107) = "Additional"
    sysCaptions_common_metadata(108) = "authors"
    sysCaptions_common_metadata(109) = "Author role"
    
    sysCaptions_common_metadata(110) = "Published y/d"
    
    sysCaptions_common_metadata(111) = "First day"
    sysCaptions_common_metadata(112) = "Last day"
    sysCaptions_common_metadata(113) = "To delete" 'Day of deletion"
    
    sysCaptions_common_metadata(114) = "gr"
    
    sysCaptions_common_metadata(115) = "Text"
    sysCaptions_common_metadata(116) = "Online picture"
    sysCaptions_common_metadata(117) = "First performer"
    sysCaptions_common_metadata(118) = "Author"
    sysCaptions_common_metadata(119) = "Additional performers"
    
    sysCaptions_common_metadata(120) = "Song/single"
    sysCaptions_common_metadata(121) = "no picture"
    
    sysCaptions_common_metadata(122) = "Genre"
    sysCaptions_common_metadata(123) = "Keywords"
    sysCaptions_common_metadata(124) = "Short info"
    sysCaptions_common_metadata(125) = "Description"
    
    sysCaptions_common_metadata(126) = "Kiemelés"
    sysCaptions_common_metadata(127) = "Fit"
    sysCaptions_common_metadata(128) = "Tempo"
    sysCaptions_common_metadata(129) = "Starting"
    
    sysCaptions_common_metadata(130) = "Ending"
    sysCaptions_common_metadata(131) = "Bpm"
    sysCaptions_common_metadata(132) = "Nincs kiemelve"
    sysCaptions_common_metadata(133) = "HIT 1"
    sysCaptions_common_metadata(134) = "HIT 2"
    sysCaptions_common_metadata(135) = "HIT 3"
    sysCaptions_common_metadata(136) = "Indul"
    sysCaptions_common_metadata(137) = "Nem indul"
    sysCaptions_common_metadata(138) = "Beúszik"
    sysCaptions_common_metadata(139) = "Lezár"
    
    sysCaptions_common_metadata(140) = "Úszik"
    sysCaptions_common_metadata(141) = "Úszva zár"
    
    sysCaptions_common_metadata(142) = "General"
    sysCaptions_common_metadata(143) = "Newsblock"
    sysCaptions_common_metadata(144) = "Commercial break"
    
    sysCaptions_common_metadata(145) = "*Adásban látható"
    sysCaptions_common_metadata(146) = "*Automatikus szerkesztésben"
    sysCaptions_common_metadata(147) = "Day filter"
    sysCaptions_common_metadata(148) = ": Bal duplaklikk: minden óra tiltása / Jobb duplaklikk: minden óra engedélyezése"
    sysCaptions_common_metadata(149) = "óra: Bal duplaklikk: minden nap tiltása / Jobb duplaklikk: minden nap engedélyezése"
    
    sysCaptions_common_metadata(150) = "disbl. all"
    sysCaptions_common_metadata(151) = "enabl. all"
    
    sysCaptions_common_metadata(152) = "Korhatár nélkül"
    sysCaptions_common_metadata(153) = "Nem közzétehetõ"
    
    sysCaptions_common_metadata(154) = "Engedélyez minden napot és órát?"
    sysCaptions_common_metadata(155) = "Tilt minden napot és órát?"
    
    sysCaptions_common_metadata(156) = "Cue points"
    
    sysCaptions_common_metadata(157) = "CLX title"
    sysCaptions_common_metadata(158) = "Ref. length"
    sysCaptions_common_metadata(159) = "Settings"
    sysCaptions_common_metadata(160) = "Starting jingle"
    
    sysCaptions_common_metadata(161) = "Underlay jingle"
    sysCaptions_common_metadata(162) = "Underlay volume"
    sysCaptions_common_metadata(163) = "Break jingle"
    sysCaptions_common_metadata(164) = "Ending jingle"
    
    sysCaptions_common_metadata(165) = "Starting"
    sysCaptions_common_metadata(166) = "Underlay"
    sysCaptions_common_metadata(167) = "Break"
    sysCaptions_common_metadata(168) = "Ending"
    sysCaptions_common_metadata(169) = "No file found"
    
    sysCaptions_common_metadata(170) = "Közremûködõ"
    sysCaptions_common_metadata(171) = "Közremûködõ"
    sysCaptions_common_metadata(172) = "biográfiai "
    sysCaptions_common_metadata(173) = "adatai"
    sysCaptions_common_metadata(174) = "Közremûködõ"
    sysCaptions_common_metadata(175) = "szerepe"
    sysCaptions_common_metadata(176) = "Editor"
    sysCaptions_common_metadata(177) = "Editor 2"
    
    sysCaptions_common_metadata(178) = "Cast"
    sysCaptions_common_metadata(179) = "No sound file found in folder"
    
    sysCaptions_common_metadata(180) = "Recording"
    sysCaptions_common_metadata(181) = "Time"
    sysCaptions_common_metadata(182) = "Record place"
    sysCaptions_common_metadata(183) = "Record mode"
    sysCaptions_common_metadata(184) = "Digitalizer"
    sysCaptions_common_metadata(185) = "Módosítás"
    sysCaptions_common_metadata(186) = "Modified"
    sysCaptions_common_metadata(187) = "Mod. place"
    sysCaptions_common_metadata(188) = "Mod. mode"
    sysCaptions_common_metadata(189) = "Modifier"
    
    sysCaptions_common_metadata(190) = "Forrás"
    sysCaptions_common_metadata(191) = "Forráshordozó"
    sysCaptions_common_metadata(192) = "Quality"
    sysCaptions_common_metadata(193) = "MFN azonosító"
    sysCaptions_common_metadata(194) = "Archív objektum"
    sysCaptions_common_metadata(195) = "rögzítõje"
    
    sysCaptions_common_metadata(196) = "Adatfelvitel"
    sysCaptions_common_metadata(197) = "Adatf. helye"
    sysCaptions_common_metadata(198) = "Adatf. módja"
    sysCaptions_common_metadata(199) = "Adatok rögzítõje"
    
    sysCaptions_common_metadata(200) = "Adatok módosítása"
    sysCaptions_common_metadata(201) = "Lektoráló"
    sysCaptions_common_metadata(202) = "Érvényesség"
    sysCaptions_common_metadata(203) = "dátuma"
    sysCaptions_common_metadata(204) = "Szerzõi jog"
    sysCaptions_common_metadata(205) = "lejárati dátuma"
    
    sysCaptions_common_metadata(206) = "Elõadó kép kivalásztása"
    sysCaptions_common_metadata(207) = "Voice kép kivalásztása"
    sysCaptions_common_metadata(208) = "Dal kép kivalásztása"
    sysCaptions_common_metadata(209) = "Elõadó"
    
    sysCaptions_common_metadata(210) = "Elsõ sugárzás dátuma"
    sysCaptions_common_metadata(211) = "Elsõ sugárzás idõpontja"
    sysCaptions_common_metadata(212) = "Elõször sugárzó adó"
    sysCaptions_common_metadata(213) = "Utolsó sugárzás"
    sysCaptions_common_metadata(214) = "Utolsó sugárzás idõpont."
    sysCaptions_common_metadata(215) = "Utolsó sugárzó adó"
    
    sysCaptions_common_metadata(216) = "További sugárzás dátuma"
    sysCaptions_common_metadata(217) = "További sugárzás idõpontja"
    sysCaptions_common_metadata(218) = "További sugárzó adó"
    sysCaptions_common_metadata(219) = "Enabled"
    
    sysCaptions_common_metadata(220) = "Kapcsolat típusa"
    sysCaptions_common_metadata(221) = "Származási hely"
    sysCaptions_common_metadata(222) = "Származási idõ"
    sysCaptions_common_metadata(223) = "Jogok"
    sysCaptions_common_metadata(224) = "Jogosultság-belsõ"
    sysCaptions_common_metadata(225) = "Jogosultság-külsõ"
    sysCaptions_common_metadata(226) = ""
    sysCaptions_common_metadata(227) = ""
    sysCaptions_common_metadata(228) = "Reference length"
    sysCaptions_common_metadata(229) = "Save as"
    
    sysCaptions_common_metadata(230) = "Munkaszám"
    sysCaptions_common_metadata(231) = "Kiegészítõ"
    sysCaptions_common_metadata(232) = "információk"
    sysCaptions_common_metadata(233) = "Author"
    sysCaptions_common_metadata(234) = "Performers"
    sysCaptions_common_metadata(235) = "Performer groups"
    sysCaptions_common_metadata(236) = "Close groups"
    sysCaptions_common_metadata(237) = "copy"
    sysCaptions_common_metadata(238) = "search"
    
    
    sysCaptions_common_metadata(239) = "Not set"
    
    sysCaptions_common_metadata(240) = "New song category"
    sysCaptions_common_metadata(241) = "New jingle category"
    sysCaptions_common_metadata(242) = "New clx category"
    sysCaptions_common_metadata(243) = "New voice category"
    sysCaptions_common_metadata(244) = "To notify"
    sysCaptions_common_metadata(245) = "Count"
    sysCaptions_common_metadata(246) = "Min. length"
    sysCaptions_common_metadata(247) = "Max. length"
    sysCaptions_common_metadata(248) = "To notify"
    sysCaptions_common_metadata(249) = "Notify person"
    
    sysCaptions_common_metadata(250) = "Saving sound"
    sysCaptions_common_metadata(251) = "Visszaállítja a kiválasztott hanganyago(ka)t?"
    sysCaptions_common_metadata(252) = "Törlés módja"
    sysCaptions_common_metadata(253) = "deleted"
    sysCaptions_common_metadata(254) = "Accessible in all stations"
    sysCaptions_common_metadata(255) = "Common categories"
    sysCaptions_common_metadata(256) = "Editing categories"
    sysCaptions_common_metadata(257) = "HIT songs"
    sysCaptions_common_metadata(258) = "*Összesen %(var1) dal"
    sysCaptions_common_metadata(259) = "*Összesen %(var1) szignál"
    sysCaptions_common_metadata(260) = "Percent"
    sysCaptions_common_metadata(261) = "Disabled"
    sysCaptions_common_metadata(262) = "In Surfer"
    sysCaptions_common_metadata(263) = "Place"
    sysCaptions_common_metadata(264) = "Source"
    sysCaptions_common_metadata(265) = "Target"
    sysCaptions_common_metadata(266) = "Export path"
    sysCaptions_common_metadata(267) = "In list"
    sysCaptions_common_metadata(268) = "Archive"
    sysCaptions_common_metadata(269) = "Print"
    sysCaptions_common_metadata(270) = "Select all"
    sysCaptions_common_metadata(271) = "Deleted"
    
    sysCaptions_common_metadata(272) = "Not yet"
    sysCaptions_common_metadata(273) = "Valid"
    sysCaptions_common_metadata(274) = "Expired"
    sysCaptions_common_metadata(275) = "To delete"
    
    sysCaptions_common_metadata(276) = "Last modified"  'sysCaptions_surfer_expression(3) =
    sysCaptions_common_metadata(277) = "Interview"
    sysCaptions_common_metadata(278) = "Compacting" ' Kompaktálás"
    
    sysCaptions_common_metadata(279) = "New category"
    sysCaptions_common_metadata(280) = "Delete category"
    sysCaptions_common_metadata(281) = "Idõsávok és sorrend"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMetadata_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageMetadata_Hungarian()
On Error GoTo ErrorHandler
    
    ' role cbo
    sysCaptions_common_metadata(0) = sysCaptions_common_expression(6)
    sysCaptions_common_metadata(1) = "Férfi elõadó"
    sysCaptions_common_metadata(2) = "Nõi elõadó"
    sysCaptions_common_metadata(3) = "Duett"
    sysCaptions_common_metadata(4) = "Csoport"
    sysCaptions_common_metadata(5) = "Instrumentális"
    
    sysCaptions_common_metadata(6) = "Acapella"
    sysCaptions_common_metadata(7) = "Vegyeskar"
    sysCaptions_common_metadata(8) = "Zongora"
    
    
    sysCaptions_common_metadata(20) = "Cím"
    sysCaptions_common_metadata(21) = "Azonosító"
    sysCaptions_common_metadata(22) = "Típus"
    sysCaptions_common_metadata(23) = "Státusz"
    sysCaptions_common_metadata(24) = "Létrehozva"
    sysCaptions_common_metadata(25) = "Módosítva"
    
    sysCaptions_common_metadata(26) = "Dal"
    sysCaptions_common_metadata(27) = "Szignál"
    sysCaptions_common_metadata(28) = "CLX"
    sysCaptions_common_metadata(29) = "Voice"
    sysCaptions_common_metadata(30) = "Reklám"
    
    sysCaptions_common_metadata(31) = "Alapadatok"
    sysCaptions_common_metadata(32) = "Tulajdonságok"
    sysCaptions_common_metadata(33) = "Tartalom"
    sysCaptions_common_metadata(34) = "MSM"
    sysCaptions_common_metadata(35) = "Gyártás"
    sysCaptions_common_metadata(36) = "Sugárzások"
    sysCaptions_common_metadata(37) = "Kapcsolat"
    sysCaptions_common_metadata(38) = "Megjegyzés"
    sysCaptions_common_metadata(39) = "Kategóriák"
    sysCaptions_common_metadata(40) = "Cue pontok"
    sysCaptions_common_metadata(41) = "Trash kezelés"
    
    sysCaptions_common_metadata(42) = "Dal tulajdonságai"
    sysCaptions_common_metadata(43) = "Szignál tulajdonságai"
    sysCaptions_common_metadata(44) = "Összetett mûsorelem tulajdonságai"
    sysCaptions_common_metadata(45) = "MSM - (Munkatársak, Szereplõk, Megszólalók)"
    sysCaptions_common_metadata(46) = "Keresés"
    sysCaptions_common_metadata(47) = "Keres"
    sysCaptions_common_metadata(48) = ""
    sysCaptions_common_metadata(49) = "Ellenõzés"
    
    sysCaptions_common_metadata(50) = "Új dal"
    sysCaptions_common_metadata(51) = "Új szignál"
    sysCaptions_common_metadata(52) = "Új CLX"
    sysCaptions_common_metadata(53) = "Új voice"
    sysCaptions_common_metadata(54) = "Új reklám"
    
    sysCaptions_common_metadata(55) = "Csere"
    sysCaptions_common_metadata(56) = "Mégse"
    sysCaptions_common_metadata(57) = "Szerkeszt"
    sysCaptions_common_metadata(58) = "Ment"
    sysCaptions_common_metadata(59) = "Töröl"
    sysCaptions_common_metadata(60) = "Módosít"
    
    sysCaptions_common_metadata(61) = "Cím"
    sysCaptions_common_metadata(62) = "Fordított cím"
    sysCaptions_common_metadata(63) = "Alternatív cím"
    sysCaptions_common_metadata(64) = "Tétel cím"
    sysCaptions_common_metadata(65) = "Minõsítés"
    sysCaptions_common_metadata(66) = "Verzió"
    sysCaptions_common_metadata(67) = "Külsõ ID"
    sysCaptions_common_metadata(68) = "Ópusz szám"
    sysCaptions_common_metadata(69) = "Rádió"
    
    sysCaptions_common_metadata(70) = "Kategória"
    sysCaptions_common_metadata(71) = "Dal kategória"
    sysCaptions_common_metadata(72) = "Szignál kategória"
    sysCaptions_common_metadata(73) = "CLX kategória"
    sysCaptions_common_metadata(74) = "Voice kategória"
    sysCaptions_common_metadata(75) = "Zsáner"
    sysCaptions_common_metadata(76) = "Stílus"
    sysCaptions_common_metadata(77) = "Nyelv"
    sysCaptions_common_metadata(78) = "Származás"
    sysCaptions_common_metadata(79) = "Korhatár"
    
    sysCaptions_common_metadata(80) = "Mttv 83. §"
    sysCaptions_common_metadata(81) = "Közszolgálat"
    sysCaptions_common_metadata(82) = "Saját gyártás"
    sysCaptions_common_metadata(83) = "Mûsorszám típ."
    
    sysCaptions_common_metadata(84) = "Hanganyag"
    sysCaptions_common_metadata(85) = "Idõtartam"
    sysCaptions_common_metadata(86) = "File mérete"
    sysCaptions_common_metadata(87) = "Formátum"
    sysCaptions_common_metadata(88) = "Elérési útja"
    sysCaptions_common_metadata(89) = "Év"
    
    sysCaptions_common_metadata(90) = "Eredeti"
    sysCaptions_common_metadata(91) = "Változat"
    sysCaptions_common_metadata(92) = "Több mûbõl álló mix"
    sysCaptions_common_metadata(93) = "Magyar"
    sysCaptions_common_metadata(94) = "Külföldi"
    
    sysCaptions_common_metadata(95) = "Elõadó 1"
    sysCaptions_common_metadata(96) = "Elõadó 2"
    sysCaptions_common_metadata(97) = "Elõadó 3"
    sysCaptions_common_metadata(98) = "További"
    sysCaptions_common_metadata(99) = "elõadók"
    
    sysCaptions_common_metadata(100) = "Elõadás módja"
    
    sysCaptions_common_metadata(101) = "Album"
    sysCaptions_common_metadata(102) = "Track sorszám"
    sysCaptions_common_metadata(103) = "Kiadó"
    sysCaptions_common_metadata(104) = "Szerzõ 1"
    sysCaptions_common_metadata(105) = "Szerzõ 2"
    sysCaptions_common_metadata(106) = "Szerzõ 3"
    sysCaptions_common_metadata(107) = "További"
    sysCaptions_common_metadata(108) = "szerzõk"
    sysCaptions_common_metadata(109) = "Szerzõ szerepe"
    
    sysCaptions_common_metadata(110) = "Kiadás év/hó."
    
    sysCaptions_common_metadata(111) = "Elsõ nap"
    sysCaptions_common_metadata(112) = "Utolsó nap"
    sysCaptions_common_metadata(113) = "Törlés dátuma"
    sysCaptions_common_metadata(114) = "cs" ' csoport
    
    sysCaptions_common_metadata(115) = "Szöveg"
    sysCaptions_common_metadata(116) = "Online kép"
    sysCaptions_common_metadata(117) = "Elsõ elõadó"
    sysCaptions_common_metadata(118) = "Szerzõ"
    sysCaptions_common_metadata(119) = "További elõadók"
    
    sysCaptions_common_metadata(120) = "Dal/kislemez"
    sysCaptions_common_metadata(121) = "nincs kép"
    
    sysCaptions_common_metadata(122) = "Mûfaj"
    sysCaptions_common_metadata(123) = "Tárgyszavak"
    sysCaptions_common_metadata(124) = "Rövid infó"
    sysCaptions_common_metadata(125) = "Leírás"
    
    
    sysCaptions_common_metadata(126) = "Kiemelés"
    sysCaptions_common_metadata(127) = "Fit"
    sysCaptions_common_metadata(128) = "Tempó"
    sysCaptions_common_metadata(129) = "Kezdés"
    
    sysCaptions_common_metadata(130) = "Vége"
    sysCaptions_common_metadata(131) = "Bpm"
    sysCaptions_common_metadata(132) = "Nincs kiemelve"
    sysCaptions_common_metadata(133) = "Kiemelt 1"
    sysCaptions_common_metadata(134) = "Kiemelt 2"
    sysCaptions_common_metadata(135) = "Kiemelt 3"
    sysCaptions_common_metadata(136) = "Indul"
    sysCaptions_common_metadata(137) = "Nem indul"
    sysCaptions_common_metadata(138) = "Beúszik"
    sysCaptions_common_metadata(139) = "Lezár"
    
    sysCaptions_common_metadata(140) = "Úszik"
    sysCaptions_common_metadata(141) = "Úszva zár"
    
    sysCaptions_common_metadata(142) = "Általános"
    sysCaptions_common_metadata(143) = "Hírblokk"
    sysCaptions_common_metadata(144) = "Reklámblokk"
    
    sysCaptions_common_metadata(145) = "Adásban látható"
    sysCaptions_common_metadata(146) = "Automatikus szerkesztésben"
    sysCaptions_common_metadata(147) = "Napszak filter"
    sysCaptions_common_metadata(148) = "Bal duplaklikk: minden óra tiltása / Jobb duplaklikk: minden óra engedélyezése"
    sysCaptions_common_metadata(149) = "Bal duplaklikk: minden nap tiltása / Jobb duplaklikk: minden nap engedélyezése"
    
    sysCaptions_common_metadata(150) = "mind tilt"
    sysCaptions_common_metadata(151) = "mind eng."
    
    sysCaptions_common_metadata(152) = "Korhatár nélkül"
    sysCaptions_common_metadata(153) = "Nem közzétehetõ"
    
    sysCaptions_common_metadata(154) = "Engedélyez minden napot és órát?"
    sysCaptions_common_metadata(155) = "Tilt minden napot és órát?"
    
    sysCaptions_common_metadata(156) = "Cue pontok"
    
    
    sysCaptions_common_metadata(157) = "CLX címe"
    sysCaptions_common_metadata(158) = "Referenc. hossz"
    sysCaptions_common_metadata(159) = "Beállítások"
    sysCaptions_common_metadata(160) = "Kezdõ szignál"
    
    sysCaptions_common_metadata(161) = "Aláfestõ zene"
    sysCaptions_common_metadata(162) = "Aláfestõ kihalkítás"
    sysCaptions_common_metadata(163) = "Elválasztó szignál"
    sysCaptions_common_metadata(164) = "Lezáró szignál"
    
    sysCaptions_common_metadata(165) = "Kezdés"
    sysCaptions_common_metadata(166) = "Aláfestõ"
    sysCaptions_common_metadata(167) = "Elválasztó"
    sysCaptions_common_metadata(168) = "Lezáró"
    sysCaptions_common_metadata(169) = "Nincs hanganyag"
    
    sysCaptions_common_metadata(170) = "Közremûködõ"
    sysCaptions_common_metadata(171) = "Közremûködõ"
    sysCaptions_common_metadata(172) = "biográfiai "
    sysCaptions_common_metadata(173) = "adatai"
    sysCaptions_common_metadata(174) = "Közremûködõ"
    sysCaptions_common_metadata(175) = "szerepe"
    sysCaptions_common_metadata(176) = "Szerkesztõ"
    sysCaptions_common_metadata(177) = "Szerkesztõ 2"
    
    sysCaptions_common_metadata(178) = "Szereposztás"
    sysCaptions_common_metadata(179) = "A könyvtárban nincs hanganyag"
    
    sysCaptions_common_metadata(180) = "Felvétel"
    sysCaptions_common_metadata(181) = "Idõpont"
    sysCaptions_common_metadata(182) = "Felvétel helye"
    sysCaptions_common_metadata(183) = "Felvétel módja"
    sysCaptions_common_metadata(184) = "Digitalizáló"
    sysCaptions_common_metadata(185) = "Módosítás"
    sysCaptions_common_metadata(186) = "Módosítva"
    sysCaptions_common_metadata(187) = "Mód. helye"
    sysCaptions_common_metadata(188) = "Mód. módja"
    sysCaptions_common_metadata(189) = "Módosító"
    
    sysCaptions_common_metadata(190) = "Forrás"
    sysCaptions_common_metadata(191) = "Forráshordozó"
    sysCaptions_common_metadata(192) = "Minõség"
    sysCaptions_common_metadata(193) = "MFN azonosító"
    sysCaptions_common_metadata(194) = "Archív objektum"
    sysCaptions_common_metadata(195) = "rögzítõje"
    
    sysCaptions_common_metadata(196) = "Adatfelvitel"
    sysCaptions_common_metadata(197) = "Adatf. helye"
    sysCaptions_common_metadata(198) = "Adatf. módja"
    sysCaptions_common_metadata(199) = "Adatok rögzítõje"
    
    sysCaptions_common_metadata(200) = "Adatok módosítása"
    sysCaptions_common_metadata(201) = "Lektoráló"
    sysCaptions_common_metadata(202) = "Érvényesség"
    sysCaptions_common_metadata(203) = "dátuma"
    sysCaptions_common_metadata(204) = "Szerzõi jog"
    sysCaptions_common_metadata(205) = "lejárati dátuma"
    
    sysCaptions_common_metadata(206) = "Elõadó kép kivalásztása"
    sysCaptions_common_metadata(207) = "Voice kép kivalásztása"
    sysCaptions_common_metadata(208) = "Dal kép kivalásztása"
    sysCaptions_common_metadata(209) = "Elõadó"
    
    sysCaptions_common_metadata(210) = "Elsõ sugárzás dátuma"
    sysCaptions_common_metadata(211) = "Elsõ sugárzás idõpontja"
    sysCaptions_common_metadata(212) = "Elõször sugárzó adó"
    sysCaptions_common_metadata(213) = "Utolsó sugárzás"
    sysCaptions_common_metadata(214) = "Utolsó sugárzás idõpont."
    sysCaptions_common_metadata(215) = "Utolsó sugárzó adó"
    
    sysCaptions_common_metadata(216) = "További sugárzás dátuma"
    sysCaptions_common_metadata(217) = "További sugárzás idõpontja"
    sysCaptions_common_metadata(218) = "További sugárzó adó"
    sysCaptions_common_metadata(219) = "Szerkeszthetõ"
    
    sysCaptions_common_metadata(220) = "Kapcsolat típusa"
    sysCaptions_common_metadata(221) = "Származási hely"
    sysCaptions_common_metadata(222) = "Származási idõ"
    sysCaptions_common_metadata(223) = "Jogok"
    sysCaptions_common_metadata(224) = "Jogosultság-belsõ"
    sysCaptions_common_metadata(225) = "Jogosultság-külsõ"
    sysCaptions_common_metadata(226) = ""
    sysCaptions_common_metadata(227) = ""
    sysCaptions_common_metadata(228) = "Referencia hossz"
    sysCaptions_common_metadata(229) = "Mentés másként"
    
    sysCaptions_common_metadata(230) = "Munkaszám"
    sysCaptions_common_metadata(231) = "Kiegészítõ"
    sysCaptions_common_metadata(232) = "információk"
    sysCaptions_common_metadata(233) = "Szerzõ"
    sysCaptions_common_metadata(234) = "Elõadók"
    sysCaptions_common_metadata(235) = "Elõadó csoportok"
    sysCaptions_common_metadata(236) = "Csoportok bezárása"
    sysCaptions_common_metadata(237) = "másol"
    sysCaptions_common_metadata(238) = "keres"
    sysCaptions_common_metadata(239) = "Nincs beállítva"
    
    sysCaptions_common_metadata(240) = "Új dal kategória"
    sysCaptions_common_metadata(241) = "Új szignál kategória"
    sysCaptions_common_metadata(242) = "Új clx kategória"
    sysCaptions_common_metadata(243) = "Új voice kategória"
    sysCaptions_common_metadata(244) = "Értesíteni"
    sysCaptions_common_metadata(245) = "Darab"
    sysCaptions_common_metadata(246) = "Min. méret"
    sysCaptions_common_metadata(247) = "Max. méret"
    sysCaptions_common_metadata(248) = "Értesítés"
    sysCaptions_common_metadata(249) = "Értesítendõ munkatárs"
    
    sysCaptions_common_metadata(250) = "Hanganyag mentése"
    sysCaptions_common_metadata(251) = "Visszaállítja a kiválasztott hanganyago(ka)t?"
    sysCaptions_common_metadata(252) = "Törlés módja"
    sysCaptions_common_metadata(253) = "törölve"
    sysCaptions_common_metadata(254) = "Minden rádióban látszik"
    sysCaptions_common_metadata(255) = "Közös kategóriák"
    sysCaptions_common_metadata(256) = "Kategóriák szerkesztése"
    sysCaptions_common_metadata(257) = "Kiemelt dalok"
    sysCaptions_common_metadata(258) = "Összesen %(var1) dal"
    sysCaptions_common_metadata(259) = "Összesen %(var1) szignál"
    sysCaptions_common_metadata(260) = "Százalék"
    
    sysCaptions_common_metadata(261) = "Tiltva"
    sysCaptions_common_metadata(262) = "Surferben"
    sysCaptions_common_metadata(263) = "Hely"
    sysCaptions_common_metadata(264) = "Forrás"
    sysCaptions_common_metadata(265) = "Cél"
    sysCaptions_common_metadata(266) = "Export mappa"
    sysCaptions_common_metadata(267) = "Listában"
    sysCaptions_common_metadata(268) = "Archívum"
    sysCaptions_common_metadata(269) = "Nyomtat"
    sysCaptions_common_metadata(270) = "Kijelöl mind"
    sysCaptions_common_metadata(271) = "Törölve"
    
    sysCaptions_common_metadata(272) = "Még nem"
    sysCaptions_common_metadata(273) = "Érvényes"
    sysCaptions_common_metadata(274) = "Lejárt"
    sysCaptions_common_metadata(275) = "Törlendõ"
    
    sysCaptions_common_metadata(276) = "Utolsó módosítás" 'sysCaptions_surfer_expression(3)
    sysCaptions_common_metadata(277) = "Interjú"
    sysCaptions_common_metadata(278) = "Kompaktálás"
    
    sysCaptions_common_metadata(279) = "Új kategória"
    sysCaptions_common_metadata(280) = "Kategória törlése"
    sysCaptions_common_metadata(281) = "Idõsávok és sorrend"
   
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMetadata_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_MetaData()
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
                Case "met_dat"
                    If thisID <= UBound(sysCaptions_common_metadata) Then sysCaptions_common_metadata(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_MetaData: " & Err.Number)
    Resume ExitFromSub
End Sub

