Attribute VB_Name = "modCommon_Internationalisation_AdminTools"
Option Explicit

Public sysCaptions_admintools_news(40) As String
Public sysCaptions_admintools_commercials(20) As String
Public sysCaptions_admintools_uac(80) As String
Public sysCaptions_admintools_player(40) As String
Public sysCaptions_admintools_reporter(10) As String
Public sysCaptions_admintools_log(10) As String
Public sysCaptions_admintools_versions(10) As String

' added 20120813
Public sysCaptions_admintools_surfer(20) As String
Public sysCaptions_admintools_recorder(10) As String
Public sysCaptions_admintools_switchout(30) As String
Public sysCaptions_admintools_rds(20) As String
Public sysCaptions_admintools_newmedia(40) As String





Public sysCaptions_admintools_languages(30) As String

Public sysCaptions_admintools_warning(30) As String
Public sysCaptions_admintools_question(20) As String
Public sysCaptions_admintools_expression(60) As String

Public sysCaptions_admintools_jobs(20) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageAdmintools_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePlayer_Hungarian
            setLanguageMusicScheduler_Hungarian
            
            selLanguagePermission_Concat
            setLanguagePermissions_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageAdmintools_English
            setLanguageMetadata_English
            setLanguagePlayer_English
            setLanguageMusicScheduler_English
            
            selLanguagePermission_Concat
            setLanguagePermissions_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageAdmintools_English()
On Error GoTo ErrorHandler
    
    Debug.Print "setLanguageAdmintools_English"
    
    sysCaptions_admintools_jobs(0) = "General"
    sysCaptions_admintools_jobs(1) = "Paths"
    sysCaptions_admintools_jobs(2) = "Radio"
    sysCaptions_admintools_jobs(3) = "Language"
    sysCaptions_admintools_jobs(4) = "Users"
    sysCaptions_admintools_jobs(5) = "Programs"
    sysCaptions_admintools_jobs(6) = "System"
    sysCaptions_admintools_jobs(7) = "Mode"
    sysCaptions_admintools_jobs(8) = "Logs"
    sysCaptions_admintools_jobs(9) = "Archiving"
    
    sysCaptions_admintools_jobs(10) = "Versions"
    
   
    
    
    
    '***********************************************************************************************
    '*** commercials english
    '***********************************************************************************************
    sysCaptions_admintools_commercials(0) = "Would You like to delete dispo zones?"
    sysCaptions_admintools_commercials(1) = "Would You like to save dispo zones?"
    sysCaptions_admintools_commercials(2) = "Dispo zones"
    sysCaptions_admintools_commercials(3) = "Day templates"
    sysCaptions_admintools_commercials(4) = "Fixed playlist item"
    sysCaptions_admintools_commercials(5) = "*Reklámblokkok szerkesztésének tiltása a Playerben"
    sysCaptions_admintools_commercials(6) = "Excell import"
    sysCaptions_admintools_commercials(7) = "Elérési utak (nem szerkeszthetõ)"
    sysCaptions_admintools_commercials(8) = "*Tételek száma"
    sysCaptions_admintools_commercials(9) = "*Listázás"
    
    sysCaptions_admintools_commercials(10) = ""
    sysCaptions_admintools_commercials(11) = ""
    sysCaptions_admintools_commercials(12) = ""
    sysCaptions_admintools_commercials(13) = ""
    sysCaptions_admintools_commercials(14) = ""
    sysCaptions_admintools_commercials(15) = ""
    sysCaptions_admintools_commercials(16) = ""
    sysCaptions_admintools_commercials(17) = ""
    sysCaptions_admintools_commercials(18) = ""
    sysCaptions_admintools_commercials(19) = ""
    
    '***********************************************************************************************
    '*** uac english
    '***********************************************************************************************
    sysCaptions_admintools_uac(0) = "User Access Control"
    
    sysCaptions_admintools_uac(1) = "*Felhasználók"
    sysCaptions_admintools_uac(2) = "*Felhasználó"
    sysCaptions_admintools_uac(3) = "*Felhasználói csoport"
    sysCaptions_admintools_uac(4) = "*Felhasználói csoportok"
    sysCaptions_admintools_uac(5) = "*Csoport"
    sysCaptions_admintools_uac(6) = "*Szûrési feltételek"
    sysCaptions_admintools_uac(7) = "*Vezetéknév"
    sysCaptions_admintools_uac(8) = "*Utónév"
    sysCaptions_admintools_uac(9) = "*Bejelentkezési név"
    
    sysCaptions_admintools_uac(10) = "*Beosztás"
    sysCaptions_admintools_uac(11) = "*Felelõs vezetõ"
    sysCaptions_admintools_uac(12) = "*Állomás"
    sysCaptions_admintools_uac(13) = "*Részleg"
    sysCaptions_admintools_uac(14) = "*Épület"
    sysCaptions_admintools_uac(15) = "*Emelet"
    sysCaptions_admintools_uac(16) = "*Ajtó"
    sysCaptions_admintools_uac(17) = "*Telefonszám"
    sysCaptions_admintools_uac(18) = "*Mellék"
    sysCaptions_admintools_uac(19) = "*Mobiltelefon"
    
    
    sysCaptions_admintools_uac(20) = "*Céges mobil"
    sysCaptions_admintools_uac(21) = "*Email"
    sysCaptions_admintools_uac(22) = "*Alap adatok"
    sysCaptions_admintools_uac(23) = "*Egyéb adatok"
    sysCaptions_admintools_uac(24) = "*Jogosultságok"
    sysCaptions_admintools_uac(25) = "*Felhasználó képe"
    sysCaptions_admintools_uac(26) = "*Kép hozzáadása"
    sysCaptions_admintools_uac(27) = "*Megjegyzés"
    sysCaptions_admintools_uac(28) = "*Jogosultság lejár"
    sysCaptions_admintools_uac(29) = "*Többszörös login engedélyezése"
    
    sysCaptions_admintools_uac(30) = "*Új felhasználó"
    sysCaptions_admintools_uac(31) = "*engedélyezett felhasználók: %(var1)\ntiltott felhasználók:  %(var2)"
    sysCaptions_admintools_uac(32) = "*Aktív felhasználók"
    sysCaptions_admintools_uac(33) = "*Ad import"
    sysCaptions_admintools_uac(34) = "*Státusz"
    sysCaptions_admintools_uac(35) = "*Jelszó"
    sysCaptions_admintools_uac(36) = "*Név"
    sysCaptions_admintools_uac(37) = "*A csoport tagjai"
    sysCaptions_admintools_uac(38) = "*Csoport"
    sysCaptions_admintools_uac(39) = "*Hitelesítés módja"
    
    sysCaptions_admintools_uac(40) = "*Hitelesítés Active Directory alapján"
    sysCaptions_admintools_uac(41) = "*Rádió hozzáférés"
    sysCaptions_admintools_uac(42) = "*Kategória adatok"
    sysCaptions_admintools_uac(43) = "*Modulok és funkciók"
    sysCaptions_admintools_uac(44) = "*Billentyûparancsok"
    sysCaptions_admintools_uac(45) = "*Program modulok"
    sysCaptions_admintools_uac(46) = "*Új csoport"
    sysCaptions_admintools_uac(47) = ""
    sysCaptions_admintools_uac(48) = ""
    sysCaptions_admintools_uac(49) = ""
    
    sysCaptions_admintools_uac(50) = "Task"
    sysCaptions_admintools_uac(51) = "*Dal kategóriák és hanganyagok"
    sysCaptions_admintools_uac(52) = "*Szignál kategóriák és hanganyagok"
    sysCaptions_admintools_uac(53) = "*CLX kategóriák és mûsorelemek"
    sysCaptions_admintools_uac(54) = "*Voice kategóriák és hanganyagok"
    sysCaptions_admintools_uac(55) = "*Hír csoportok és kategóriák"
    sysCaptions_admintools_uac(56) = ""
    sysCaptions_admintools_uac(57) = ""
    sysCaptions_admintools_uac(58) = ""
    sysCaptions_admintools_uac(59) = ""
    
    sysCaptions_admintools_uac(60) = "VIS"
    sysCaptions_admintools_uac(61) = "MOD"
    sysCaptions_admintools_uac(62) = "NEW"
    sysCaptions_admintools_uac(63) = "DEL"
    sysCaptions_admintools_uac(64) = "ONA"
    sysCaptions_admintools_uac(65) = "Access"
    sysCaptions_admintools_uac(66) = "Function"
    
    sysCaptions_admintools_uac(70) = "*Jelszó megadása"
    sysCaptions_admintools_uac(71) = "*Jelszó csere"
    sysCaptions_admintools_uac(72) = "*Nem egyezik a két jelszó!"
    sysCaptions_admintools_uac(73) = "*A jelszó hossza %(var1) és %(var2) karakter között lehet!"
    sysCaptions_admintools_uac(74) = "*Jelszó újra"
    
    '***********************************************************************************************
    '*** player english
    '***********************************************************************************************
    sysCaptions_admintools_player(1) = "*Szoftveres mixelés"
    sysCaptions_admintools_player(2) = ""
    sysCaptions_admintools_player(3) = "*Elõadó/Dal figyelmeztetés"
    sysCaptions_admintools_player(4) = "*Playlist betûméret"
    sysCaptions_admintools_player(5) = "2 sor"
    sysCaptions_admintools_player(6) = "*Multi playlist betûméret n/cs"
    
    sysCaptions_admintools_player(7) = "*Hangkártya beállítások (saját gép)"
    
    sysCaptions_admintools_player(8) = "*FaderStart aktív"
    sysCaptions_admintools_player(9) = "*Inverz parancsok"
    sysCaptions_admintools_player(10) = "*Közös beállítások"
    sysCaptions_admintools_player(11) = "Crossfade"
    
        
    '***********************************************************************************************
    '*** surfer english "adm_srf"
    '***********************************************************************************************

    sysCaptions_admintools_surfer(1) = "*Surfer CartsWall beállítások (saját)"
    sysCaptions_admintools_surfer(2) = "*CartsWall 1/2 beállítások (saját)"
    sysCaptions_admintools_surfer(3) = "Items"
    sysCaptions_admintools_surfer(4) = "*Keresési találatok megjelenítése a browser ablakban"
    sysCaptions_admintools_surfer(5) = "*Sound Browser (közös beállítás)"
    
    '***********************************************************************************************
    '*** recorder english   "adm_rec"
    '***********************************************************************************************
    sysCaptions_admintools_recorder(1) = "*Hangkártya beállítások (saját gép)"
    sysCaptions_admintools_recorder(2) = "*Felvétenél figyelmeztés ha nincs elmentve"
    sysCaptions_admintools_recorder(3) = "*Biztonsági másolat készítése"
    sysCaptions_admintools_recorder(4) = "Blue"
    sysCaptions_admintools_recorder(5) = "Orange"
    sysCaptions_admintools_recorder(6) = "Waveform color"
    sysCaptions_admintools_recorder(7) = ""
    sysCaptions_admintools_recorder(8) = ""
    
    '***********************************************************************************************
    '*** switchout english   "adm_swi"
    '***********************************************************************************************
    sysCaptions_admintools_switchout(1) = "Common settings"
    sysCaptions_admintools_switchout(2) = "*Lekapcsolások idõzítése"
    sysCaptions_admintools_switchout(3) = "*Player beállítások (saját gép)"
    sysCaptions_admintools_switchout(4) = "This station uses SwitchOut"
    sysCaptions_admintools_switchout(5) = "Player is"
    sysCaptions_admintools_switchout(6) = "Slave computer"
    sysCaptions_admintools_switchout(7) = "Slave port"
    sysCaptions_admintools_switchout(8) = ""
    
    sysCaptions_admintools_switchout(9) = "SwitchOut is enabled"
    sysCaptions_admintools_switchout(10) = "Player host computer"
    sysCaptions_admintools_switchout(11) = "Player port"
    sysCaptions_admintools_switchout(12) = "Volume position by timer table"
    sysCaptions_admintools_switchout(13) = "Activate timer"
    sysCaptions_admintools_switchout(14) = "Start Player on local"
    sysCaptions_admintools_switchout(15) = "Stop Player on external"
    sysCaptions_admintools_switchout(16) = "Local/external captions"
    sysCaptions_admintools_switchout(17) = "Switch fade in/out time"
    sysCaptions_admintools_switchout(18) = "Serial port"
    sysCaptions_admintools_switchout(19) = "Control string"
    sysCaptions_admintools_switchout(20) = "*Hangkártya beállítások (csak saját gépen)"
    sysCaptions_admintools_switchout(21) = "Input ID"
    sysCaptions_admintools_switchout(22) = "player socket figyelés"
    
    '***********************************************************************************************
    '*** news english
    '***********************************************************************************************
    sysCaptions_admintools_news(1) = "Spelling check done."
    sysCaptions_admintools_news(2) = "Word is not found"
    sysCaptions_admintools_news(3) = "News groups and categories"
    sysCaptions_admintools_news(4) = "News group settings"
    sysCaptions_admintools_news(5) = "News group"
    sysCaptions_admintools_news(6) = "Prefix"
    sysCaptions_admintools_news(7) = "*Reklámblokkokat nem szerkeszthet a 42news programban, válasszon másik clx kategóriát!"
    sysCaptions_admintools_news(8) = "*Nevezze el a hír csoportot!"
    sysCaptions_admintools_news(9) = "*Adja meg a használt mûsorelem-csoportot!"
    sysCaptions_admintools_news(10) = "*Adjon meg voice csoportot a hírek hanganyagainak!"
    sysCaptions_admintools_news(11) = "*Adjon meg voice csoportot az interjúknak!"
    sysCaptions_admintools_news(12) = "*Adjon meg voice csoportot a hírek hanganyagainak vagy válassza az automatikus voice csoport készítést!"
    sysCaptions_admintools_news(13) = "*Adjon meg voice csoportot az interjúknak vagy válassza az automatikus voice csoport készítést!"
    sysCaptions_admintools_news(14) = "*Nevezze el a kategóriát!"
    sysCaptions_admintools_news(15) = "*Voice csoport automatikus készítése"
    sysCaptions_admintools_news(16) = "News category settings"
    sysCaptions_admintools_news(17) = "News category"
    sysCaptions_admintools_news(18) = "External news source"
    sysCaptions_admintools_news(19) = "News readers"
    
    sysCaptions_admintools_news(20) = "*Alapértelmezett érvényességi idõ"
    sysCaptions_admintools_news(21) = "*Sorszám a hírblokkban"
    sysCaptions_admintools_news(22) = "*Felvétel engedélyezve"
    sysCaptions_admintools_news(23) = "*Felvétel tiltása"
    sysCaptions_admintools_news(24) = "*Hírlista  beállítások"
    sysCaptions_admintools_news(25) = "*Sorszám a hírlistában"
    sysCaptions_admintools_news(26) = "*Hír szerkesztés beállítások"
    sysCaptions_admintools_news(27) = "*Interjú másolat"
    sysCaptions_admintools_news(28) = "*Hírblokk beállítások"
    sysCaptions_admintools_news(29) = "*Headline kizárólagos használata"
    
    sysCaptions_admintools_news(30) = "%(var1) days"
    sysCaptions_admintools_news(31) = "%(var1) week"
    sysCaptions_admintools_news(32) = "%(var1) months"
    
    '***********************************************************************************************
    '*** reporter english
    '***********************************************************************************************
    sysCaptions_admintools_reporter(1) = "Playlist.hu settings"
    sysCaptions_admintools_reporter(2) = ""
    
    '***********************************************************************************************
    '*** rds english
    '***********************************************************************************************
    sysCaptions_admintools_rds(1) = "PIRA settings"
    sysCaptions_admintools_rds(2) = "*Port áthidalása"
    sysCaptions_admintools_rds(3) = "*Alapértelmezett szöveg"
    sysCaptions_admintools_rds(4) = "*WAV fájloknál alapértelmezett szöveg"
    sysCaptions_admintools_rds(5) = ""
    sysCaptions_admintools_rds(6) = ""
    sysCaptions_admintools_rds(7) = ""
    sysCaptions_admintools_rds(8) = ""
    sysCaptions_admintools_rds(9) = ""
    
    sysCaptions_admintools_rds(10) = ""
    
    '***********************************************************************************************
    '*** newmedia english
    '***********************************************************************************************
    sysCaptions_admintools_newmedia(1) = ""
    sysCaptions_admintools_newmedia(2) = "*Aktiválás"
    sysCaptions_admintools_newmedia(3) = "Teletext"
    sysCaptions_admintools_newmedia(4) = ""
    sysCaptions_admintools_newmedia(5) = "FTP"
    sysCaptions_admintools_newmedia(6) = "MySQL"
    sysCaptions_admintools_newmedia(7) = "MySQL tables"
    sysCaptions_admintools_newmedia(8) = ""
    sysCaptions_admintools_newmedia(9) = ""
    
    sysCaptions_admintools_newmedia(10) = "OnAir XML"
    sysCaptions_admintools_newmedia(11) = "News XML"
    sysCaptions_admintools_newmedia(12) = "*Képújság mappa"
    sysCaptions_admintools_newmedia(13) = "*Hír kategóriák: képújság"
    sysCaptions_admintools_newmedia(14) = "*Nem szerepel a listában"
    sysCaptions_admintools_newmedia(15) = "Last %(var1) news"
    sysCaptions_admintools_newmedia(16) = ""
    sysCaptions_admintools_newmedia(17) = ""
    sysCaptions_admintools_newmedia(18) = ""
    sysCaptions_admintools_newmedia(19) = ""
    
    sysCaptions_admintools_newmedia(20) = "FTP settings"
    sysCaptions_admintools_newmedia(21) = "FTP folder settings"
    sysCaptions_admintools_newmedia(22) = "*news képek"
    sysCaptions_admintools_newmedia(23) = "*news miniatûrök"
    sysCaptions_admintools_newmedia(24) = "*hírek XML"
    sysCaptions_admintools_newmedia(25) = "*onair XML"
    sysCaptions_admintools_newmedia(26) = "*onair XML típus"
    sysCaptions_admintools_newmedia(27) = "*mûsorok"
    sysCaptions_admintools_newmedia(28) = "*mûsorvezetõk"
    sysCaptions_admintools_newmedia(29) = "*elõadói képek"
    sysCaptions_admintools_newmedia(30) = "%(var1) seconds"
    sysCaptions_admintools_newmedia(31) = "%(var1) minutes"
    sysCaptions_admintools_newmedia(32) = "%(var1) hours"
    
    
    '***********************************************************************************************
    '*** log english
    '***********************************************************************************************
    sysCaptions_admintools_log(1) = "Basic events"
    
    '***********************************************************************************************
    '*** versions english
    '***********************************************************************************************
    sysCaptions_admintools_versions(1) = "delete computer data"
    sysCaptions_admintools_versions(2) = "*Törli a %(var1) számítógép verzió adatait?"
    
    
    
    '***********************************************************************************************
    '*** languages english
    '***********************************************************************************************
    sysCaptions_admintools_languages(1) = "Discovering available language packs" 'A rendelkezésre álló nyelvi csomagok ellenõrzése"
    sysCaptions_admintools_languages(2) = "There are %(var1) language packs on host"
    sysCaptions_admintools_languages(3) = "None language pack found on server at the moment"
    sysCaptions_admintools_languages(4) = "*A nyelvi csomagok letöltése befejezõdött"
    sysCaptions_admintools_languages(5) = "There are %(var1) language pack installed"
    sysCaptions_admintools_languages(6) = "Downloading %(var1)"
    sysCaptions_admintools_languages(7) = ""
    sysCaptions_admintools_languages(8) = "An error occurred in communicating with the host, check the internet connection"
    sysCaptions_admintools_languages(9) = "Can't find %(var1) pack on server"
    
    sysCaptions_admintools_languages(10) = "%(var1) downloaded successfully"
    sysCaptions_admintools_languages(11) = ""
    sysCaptions_admintools_languages(12) = "" 'There are %(var1) language pack installed"
    sysCaptions_admintools_languages(13) = "Connecting to the language host"
    sysCaptions_admintools_languages(14) = "Successfully connected to the host"
    sysCaptions_admintools_languages(15) = "Pack"
    sysCaptions_admintools_languages(16) = ""
    sysCaptions_admintools_languages(17) = ""
    sysCaptions_admintools_languages(18) = ""
    sysCaptions_admintools_languages(19) = ""

    
    
    '***********************************************************************************************
    '*** warning english
    '***********************************************************************************************
    sysCaptions_admintools_warning(1) = "Can't find system file!"
    sysCaptions_admintools_warning(2) = "AdminTools is already running!"

    
    '***********************************************************************************************
    '*** expression english
    '***********************************************************************************************
    
    sysCaptions_admintools_expression(1) = "Program"
    sysCaptions_admintools_expression(2) = "Common"
    sysCaptions_admintools_expression(3) = "Profiles"
    
    sysCaptions_admintools_expression(4) = "*Elérési utak beállítása"
    sysCaptions_admintools_expression(5) = "*Mappa tallózása"
    sysCaptions_admintools_expression(6) = "*Beírás kézzel"
    sysCaptions_admintools_expression(7) = "*Hanganyag mappák beállítása a közös mappa alapján"
    sysCaptions_admintools_expression(8) = "Local play"
    sysCaptions_admintools_expression(9) = ""
    
    sysCaptions_admintools_expression(10) = "Local play is not enabled"
    sysCaptions_admintools_expression(11) = "Local play is enabled"
    
    sysCaptions_admintools_expression(12) = "*Új rádió profil"
    sysCaptions_admintools_expression(13) = "*Nevezze el az új rádió profilt!"
    
    sysCaptions_admintools_expression(15) = "Port Nr"
    sysCaptions_admintools_expression(16) = "*MultiChannel üzemmódban látszik"
    
    sysCaptions_admintools_expression(17) = "*Ezen a számítógépen"
    sysCaptions_admintools_expression(18) = "*Lejátszó program kiválasztása"
    sysCaptions_admintools_expression(19) = "*MultiChannel használata"
    
    sysCaptions_admintools_expression(20) = "Internal ID"
    sysCaptions_admintools_expression(21) = "OnAir computer"
    
    sysCaptions_admintools_expression(22) = "*Letöltött nyelvek"
    sysCaptions_admintools_expression(23) = "Download languages"
    sysCaptions_admintools_expression(24) = "Default language"
    sysCaptions_admintools_expression(25) = "%(var1) beállítása alapértelmezett nyelvként"
    
    sysCaptions_admintools_expression(30) = "Font size"
    sysCaptions_admintools_expression(31) = "This computer"
    sysCaptions_admintools_expression(32) = "*A beállítások hiányzanak"
    
    sysCaptions_admintools_expression(33) = "Common settings"
    sysCaptions_admintools_expression(34) = "Font type"
    
    sysCaptions_admintools_expression(35) = "Close log"
    
    '***********************************************************************************************
    '*** question english
    '***********************************************************************************************
    sysCaptions_admintools_question(1) = "*Készít új rádió profilt?"
    sysCaptions_admintools_question(2) = "*Indítsam a nyelvek letöltését?"
    sysCaptions_admintools_question(3) = "*Hiányzanak a nyelvi csomagok, indítsam a letöltést?"
    sysCaptions_admintools_question(4) = ""
    sysCaptions_admintools_question(5) = ""
    sysCaptions_admintools_question(6) = ""
    sysCaptions_admintools_question(7) = ""
    sysCaptions_admintools_question(8) = ""
    sysCaptions_admintools_question(9) = ""
    
    sysCaptions_admintools_question(10) = ""
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageAdmintools_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageAdmintools_Hungarian()
On Error GoTo ErrorHandler
    
    Debug.Print "setLanguageAdmintools_Hungarian"
    
    sysCaptions_admintools_jobs(0) = "Általános"
    sysCaptions_admintools_jobs(1) = "Elérési utak"
    sysCaptions_admintools_jobs(2) = "Rádió"
    sysCaptions_admintools_jobs(3) = "Nyelvek"
    sysCaptions_admintools_jobs(4) = "Felhasználók"
    sysCaptions_admintools_jobs(5) = "Programok"
    sysCaptions_admintools_jobs(6) = "Rendszer"
    sysCaptions_admintools_jobs(7) = "Üzemmód"
    sysCaptions_admintools_jobs(8) = "Naplók"
    sysCaptions_admintools_jobs(9) = "Archiválás"
    
    sysCaptions_admintools_jobs(10) = "Verziók"
    sysCaptions_admintools_jobs(11) = ""
    sysCaptions_admintools_jobs(12) = ""
    sysCaptions_admintools_jobs(13) = ""
    sysCaptions_admintools_jobs(14) = ""
    sysCaptions_admintools_jobs(15) = ""
    sysCaptions_admintools_jobs(16) = ""
    sysCaptions_admintools_jobs(17) = ""
    sysCaptions_admintools_jobs(18) = ""
    sysCaptions_admintools_jobs(19) = ""
    
    
    
    
    '***********************************************************************************************
    '*** commercials hungarian
    '***********************************************************************************************
    
    sysCaptions_admintools_commercials(0) = "Törli a reklámsáv beállítást?"
    sysCaptions_admintools_commercials(1) = "Menti a reklámsáv beállítást?"
    sysCaptions_admintools_commercials(2) = "Idõsávok"
    sysCaptions_admintools_commercials(3) = "Napi sablonok"
    sysCaptions_admintools_commercials(4) = "Fix mûsorelem"
    sysCaptions_admintools_commercials(5) = "Reklámblokkok szerkesztésének tiltása a Playerben"
    sysCaptions_admintools_commercials(6) = "Excell import"
    sysCaptions_admintools_commercials(7) = "Elérési utak (nem szerkeszthetõ)"
    sysCaptions_admintools_commercials(8) = "Tételek száma"
    sysCaptions_admintools_commercials(9) = "Listázás"
    
    sysCaptions_admintools_commercials(10) = ""
    sysCaptions_admintools_commercials(11) = ""
    sysCaptions_admintools_commercials(12) = ""
    sysCaptions_admintools_commercials(13) = ""
    sysCaptions_admintools_commercials(14) = ""
    sysCaptions_admintools_commercials(15) = ""
    sysCaptions_admintools_commercials(16) = ""
    sysCaptions_admintools_commercials(17) = ""
    sysCaptions_admintools_commercials(18) = ""
    sysCaptions_admintools_commercials(19) = ""
    
    
    '***********************************************************************************************
    '*** uac hungarian
    '***********************************************************************************************
    sysCaptions_admintools_uac(0) = "Felhasználói Hozzáférés Kezelés"
    
    sysCaptions_admintools_uac(1) = "Felhasználók"
    sysCaptions_admintools_uac(2) = "Felhasználó"
    sysCaptions_admintools_uac(3) = "Felhasználói csoport"
    sysCaptions_admintools_uac(4) = "Felhasználói csoportok"
    sysCaptions_admintools_uac(5) = "Csoport"
    sysCaptions_admintools_uac(6) = "Szûrési feltételek"
    sysCaptions_admintools_uac(7) = "Vezetéknév"
    sysCaptions_admintools_uac(8) = "Utónév"
    sysCaptions_admintools_uac(9) = "Bejelentkezési név"
    
    sysCaptions_admintools_uac(10) = "Beosztás"
    sysCaptions_admintools_uac(11) = "Felelõs vezetõ"
    sysCaptions_admintools_uac(12) = "Állomás"
    sysCaptions_admintools_uac(13) = "Részleg"
    sysCaptions_admintools_uac(14) = "Épület"
    sysCaptions_admintools_uac(15) = "Emelet"
    sysCaptions_admintools_uac(16) = "Ajtó"
    sysCaptions_admintools_uac(17) = "Telefonszám"
    sysCaptions_admintools_uac(18) = "Mellék"
    sysCaptions_admintools_uac(19) = "Mobiltelefon"
    
    
    sysCaptions_admintools_uac(20) = "Céges mobil"
    sysCaptions_admintools_uac(21) = "Email"
    sysCaptions_admintools_uac(22) = "Alap adatok"
    sysCaptions_admintools_uac(23) = "Egyéb adatok"
    sysCaptions_admintools_uac(24) = "Jogosultságok"
    sysCaptions_admintools_uac(25) = "Felhasználó képe"
    sysCaptions_admintools_uac(26) = "Kép hozzáadása"
    sysCaptions_admintools_uac(27) = "Megjegyzés"
    sysCaptions_admintools_uac(28) = "Jogosultság lejár"
    sysCaptions_admintools_uac(29) = "Többszörös login engedélyezése"
    
    sysCaptions_admintools_uac(30) = "Új felhasználó"
    sysCaptions_admintools_uac(31) = "engedélyezett felhasználók: %(var1)\ntiltott felhasználók:  %(var2)"
    sysCaptions_admintools_uac(32) = "Aktív felhasználók"
    sysCaptions_admintools_uac(33) = "Ad import"
    sysCaptions_admintools_uac(34) = "Státusz"
    sysCaptions_admintools_uac(35) = "Jelszó"
    sysCaptions_admintools_uac(36) = "Név"
    sysCaptions_admintools_uac(37) = "A csoport tagjai"
    sysCaptions_admintools_uac(38) = "Csoport"
    sysCaptions_admintools_uac(39) = "Hitelesítés módja"
    
    sysCaptions_admintools_uac(40) = "Hitelesítés Active Directory alapján"
    sysCaptions_admintools_uac(41) = "Rádió hozzáférés"
    sysCaptions_admintools_uac(42) = "Kategória adatok"
    sysCaptions_admintools_uac(43) = "Modulok és funkciók"
    sysCaptions_admintools_uac(44) = "Billentyûparancsok"
    sysCaptions_admintools_uac(45) = "Program modulok"
    sysCaptions_admintools_uac(46) = "Új csoport"
    sysCaptions_admintools_uac(47) = ""
    sysCaptions_admintools_uac(48) = ""
    sysCaptions_admintools_uac(49) = ""
    
    sysCaptions_admintools_uac(50) = "Feladat"
    sysCaptions_admintools_uac(51) = "Dal kategóriák és hanganyagok"
    sysCaptions_admintools_uac(52) = "Szignál kategóriák és hanganyagok"
    sysCaptions_admintools_uac(53) = "CLX kategóriák és mûsorelemek"
    sysCaptions_admintools_uac(54) = "Voice kategóriák és hanganyagok"
    sysCaptions_admintools_uac(55) = "Hír csoportok és kategóriák"
    sysCaptions_admintools_uac(56) = ""
    sysCaptions_admintools_uac(57) = ""
    sysCaptions_admintools_uac(58) = ""
    sysCaptions_admintools_uac(59) = ""
    
    sysCaptions_admintools_uac(60) = "LÁT"
    sysCaptions_admintools_uac(61) = "MÓD"
    sysCaptions_admintools_uac(62) = "ÚJ"
    sysCaptions_admintools_uac(63) = "TÖR"
    sysCaptions_admintools_uac(64) = "ADÁS"
    sysCaptions_admintools_uac(65) = "Hozzáférés"
    sysCaptions_admintools_uac(66) = "Funkció"
    sysCaptions_admintools_uac(67) = ""
    sysCaptions_admintools_uac(68) = ""
    sysCaptions_admintools_uac(69) = ""
    
    sysCaptions_admintools_uac(70) = "Jelszó megadása"
    sysCaptions_admintools_uac(71) = "Jelszó csere"
    sysCaptions_admintools_uac(72) = "Nem egyezik a két jelszó!"
    sysCaptions_admintools_uac(73) = "A jelszó hossza %(var1) és %(var2) karakter között lehet!"
    sysCaptions_admintools_uac(74) = "Jelszó újra"
    sysCaptions_admintools_uac(75) = ""
    sysCaptions_admintools_uac(76) = ""
    sysCaptions_admintools_uac(77) = ""
    sysCaptions_admintools_uac(78) = ""
    sysCaptions_admintools_uac(79) = ""
    
    
    '***********************************************************************************************
    '*** player hungarian
    '***********************************************************************************************
    sysCaptions_admintools_player(1) = "Szoftveres mixelés"
    sysCaptions_admintools_player(2) = ""
    sysCaptions_admintools_player(3) = "Elõadó/Dal figyelmeztetés"
    sysCaptions_admintools_player(4) = "Playlist betûméret"
    sysCaptions_admintools_player(5) = "2 sor"
    sysCaptions_admintools_player(6) = "Multi playlist betûméret n/cs"
    
    sysCaptions_admintools_player(7) = "Hangkártya beállítások (saját gép)"
    
    sysCaptions_admintools_player(8) = "FaderStart aktív"
    sysCaptions_admintools_player(9) = "Inverz parancsok"
    sysCaptions_admintools_player(10) = "Közös beállítások"
    sysCaptions_admintools_player(11) = "Átúsztatás"
    
    '***********************************************************************************************
    '*** surfer hungarian
    '***********************************************************************************************

    sysCaptions_admintools_surfer(1) = "Surfer CartsWall beállítások (saját)"
    sysCaptions_admintools_surfer(2) = "CartsWall 1/2 beállítások (saját)"
    sysCaptions_admintools_surfer(3) = "Elemek"
    sysCaptions_admintools_surfer(4) = "Keresési találatok megjelenítése a browser ablakban"
    sysCaptions_admintools_surfer(5) = "Sound Browser (közös beállítás)"
    
    '***********************************************************************************************
    '*** recorder hungarian
    '***********************************************************************************************
    sysCaptions_admintools_recorder(1) = "Hangkártya beállítások (saját gép)"
    sysCaptions_admintools_recorder(2) = "Felvétenél figyelmeztés ha nincs elmentve"
    sysCaptions_admintools_recorder(3) = "Biztonsági másolat készítése"
    sysCaptions_admintools_recorder(4) = "Kék"
    sysCaptions_admintools_recorder(5) = "Narancssárga"
    sysCaptions_admintools_recorder(6) = "Hullámforma színe"
    sysCaptions_admintools_recorder(7) = ""
    sysCaptions_admintools_recorder(8) = ""
    
    '***********************************************************************************************
    '*** switchout hungarian  "adm_swi"
    '***********************************************************************************************
    sysCaptions_admintools_switchout(1) = "Közös beállítások"
    sysCaptions_admintools_switchout(2) = "Lekapcsolások idõzítése"
    sysCaptions_admintools_switchout(3) = "Player beállítások (saját gép)"
    sysCaptions_admintools_switchout(4) = "Ez a rádió használja a SwitchOut-ot"
    sysCaptions_admintools_switchout(5) = "Lejátszó"
    sysCaptions_admintools_switchout(6) = "Slave számítógép"
    sysCaptions_admintools_switchout(7) = "Slave port"
    sysCaptions_admintools_switchout(8) = ""
    
    sysCaptions_admintools_switchout(9) = "Lekapcsolás engedélyezve"
    sysCaptions_admintools_switchout(10) = "Player számítógép"
    sysCaptions_admintools_switchout(11) = "Player port"
    sysCaptions_admintools_switchout(12) = "Lekapcsolások a táblázat alapján"
    sysCaptions_admintools_switchout(13) = "Idõzítõ aktiválása"
    sysCaptions_admintools_switchout(14) = "Player indítása helyi kapcsolásnál"
    sysCaptions_admintools_switchout(15) = "Player stop külsõ kapcsolásnál"
    sysCaptions_admintools_switchout(16) = "Local/external megnevezések"
    sysCaptions_admintools_switchout(17) = "Switch fade in/out idõ"
    sysCaptions_admintools_switchout(18) = "Soros port"
    sysCaptions_admintools_switchout(19) = "Vezérlõ sztring"
    sysCaptions_admintools_switchout(20) = "Hangkártya beállítások (csak saját gépen)"
    sysCaptions_admintools_switchout(21) = "Bemenet ID"
    sysCaptions_admintools_switchout(22) = "player socket figyelés"
    
    '***********************************************************************************************
    '*** news hungarian
    '***********************************************************************************************
    sysCaptions_admintools_news(1) = "A helyesírás-ellenõrzés megtörtént."
    sysCaptions_admintools_news(2) = "Nincs telepített szövegszerkesztõ!"
    sysCaptions_admintools_news(3) = "Hír csoportok és kategóriák"
    sysCaptions_admintools_news(4) = "Hír csoport beállítások"
    sysCaptions_admintools_news(5) = "Hír csoport"
    sysCaptions_admintools_news(6) = "Elõtag"
    sysCaptions_admintools_news(7) = "Reklámblokkokat nem szerkeszthet a 42news programban, válasszon másik clx kategóriát!"
    sysCaptions_admintools_news(8) = "Nevezze el a hír csoportot!"
    sysCaptions_admintools_news(9) = "Adja meg a használt clx kategóriát!"
    sysCaptions_admintools_news(10) = "Adjon meg voice kategóriát a hírek hanganyagainak!"
    sysCaptions_admintools_news(11) = "Adjon meg voice kategóriát az interjúknak!"
    sysCaptions_admintools_news(12) = "Adjon meg voice kategóriát a hírek hanganyagainak vagy válassza az automatikus voice kategóriát készítést!"
    sysCaptions_admintools_news(13) = "Adjon meg voice kategóriát az interjúknak vagy válassza az automatikus voice kategóriát készítést!"
    sysCaptions_admintools_news(14) = "Nevezze el a kategóriát!"
    sysCaptions_admintools_news(15) = "Voice csoport automatikus készítése"
    sysCaptions_admintools_news(16) = "Kategória beállítások"
    sysCaptions_admintools_news(17) = "Hír kategória"
    sysCaptions_admintools_news(18) = "Külsõ hírforrás"
    sysCaptions_admintools_news(19) = "Hírolvasók"
    
    sysCaptions_admintools_news(20) = "Alapértelmezett érvényességi idõ"
    sysCaptions_admintools_news(21) = "Sorszám a hírblokkban"
    sysCaptions_admintools_news(22) = "Felvétel engedélyezve"
    sysCaptions_admintools_news(23) = "Felvétel tiltása"
    sysCaptions_admintools_news(24) = "Hírlista  beállítások"
    sysCaptions_admintools_news(25) = "Sorszám a hírlistában"
    sysCaptions_admintools_news(26) = "Hír szerkesztés beállítások"
    sysCaptions_admintools_news(27) = "Interjú másolat"
    sysCaptions_admintools_news(28) = "Hírblokk beállítások"
    sysCaptions_admintools_news(29) = "Headline kizárólagos használata"
    
    sysCaptions_admintools_news(30) = "%(var1) nap"
    sysCaptions_admintools_news(31) = "%(var1) hét"
    sysCaptions_admintools_news(32) = "%(var1) hónap"
    
    '***********************************************************************************************
    '*** reporter hungarian
    '***********************************************************************************************
    sysCaptions_admintools_reporter(1) = "Playlist.hu beállítások"
    sysCaptions_admintools_reporter(2) = ""
    
    '***********************************************************************************************
    '*** rds hungarian
    '***********************************************************************************************
    sysCaptions_admintools_rds(1) = "PIRA beállítások"
    sysCaptions_admintools_rds(2) = "Port áthidalása"
    sysCaptions_admintools_rds(3) = "Alapértelmezett szöveg"
    sysCaptions_admintools_rds(4) = "WAV fájloknál alapértelmezett szöveg"
    sysCaptions_admintools_rds(5) = ""
    sysCaptions_admintools_rds(6) = ""
    sysCaptions_admintools_rds(7) = ""
    sysCaptions_admintools_rds(8) = ""
    sysCaptions_admintools_rds(9) = ""
    
    sysCaptions_admintools_rds(10) = ""
    
    '***********************************************************************************************
    '*** newmedia hungarian
    '***********************************************************************************************
    sysCaptions_admintools_newmedia(1) = ""
    sysCaptions_admintools_newmedia(2) = "Aktiválás"
    sysCaptions_admintools_newmedia(3) = "Képújság"
    sysCaptions_admintools_newmedia(4) = ""
    sysCaptions_admintools_newmedia(5) = "FTP"
    sysCaptions_admintools_newmedia(6) = "MySQL"
    sysCaptions_admintools_newmedia(7) = "MySQL táblák"
    sysCaptions_admintools_newmedia(8) = ""
    sysCaptions_admintools_newmedia(9) = ""
    
    sysCaptions_admintools_newmedia(10) = "OnAir XML"
    sysCaptions_admintools_newmedia(11) = "News XML"
    sysCaptions_admintools_newmedia(12) = "Képújság mappa"
    sysCaptions_admintools_newmedia(13) = "Hír kategóriák: képújság"
    sysCaptions_admintools_newmedia(14) = "Nem szerepel a listában"
    sysCaptions_admintools_newmedia(15) = "Utolsó %(var1) hír"
    sysCaptions_admintools_newmedia(16) = ""
    sysCaptions_admintools_newmedia(17) = ""
    sysCaptions_admintools_newmedia(18) = ""
    sysCaptions_admintools_newmedia(19) = ""
    
    sysCaptions_admintools_newmedia(20) = "FTP beállítások"
    sysCaptions_admintools_newmedia(21) = "FTP könyvtár beállítások"
    sysCaptions_admintools_newmedia(22) = "news képek"
    sysCaptions_admintools_newmedia(23) = "news miniatûrök"
    sysCaptions_admintools_newmedia(24) = "hírek XML"
    sysCaptions_admintools_newmedia(25) = "onair XML"
    sysCaptions_admintools_newmedia(26) = "onair XML típus"
    sysCaptions_admintools_newmedia(27) = "mûsorok"
    sysCaptions_admintools_newmedia(28) = "mûsorvezetõk"
    sysCaptions_admintools_newmedia(29) = "elõadói képek"
    sysCaptions_admintools_newmedia(30) = "%(var1) másodperc"
    sysCaptions_admintools_newmedia(31) = "%(var1) perc"
    sysCaptions_admintools_newmedia(32) = "%(var1) óra"
    
    
    '***********************************************************************************************
    '*** log hungarian
    '***********************************************************************************************
    sysCaptions_admintools_log(1) = "Alap események"
    
    '***********************************************************************************************
    '*** verziók hungarian
    '***********************************************************************************************
    sysCaptions_admintools_versions(1) = "számítógép törlése"
    sysCaptions_admintools_versions(2) = "Törli a %(var1) számítógép verzió adatait?"
    
    '***********************************************************************************************
    '*** nyelvek hungarian
    '***********************************************************************************************
    sysCaptions_admintools_languages(1) = "A rendelkezésre álló nyelvi csomagok ellenõrzése"
    sysCaptions_admintools_languages(2) = "%(var1) nyelv csomag található"
    sysCaptions_admintools_languages(3) = "Nincs letölthetõ nyelvi csomag"
    sysCaptions_admintools_languages(4) = "A nyelvi csomagok letöltése befejezõdött"
    sysCaptions_admintools_languages(5) = "Összesen %(var1) nyelvi csomagot telepítettünk"
    sysCaptions_admintools_languages(6) = "Letöltés: %(var1)"
    sysCaptions_admintools_languages(7) = ""
    sysCaptions_admintools_languages(8) = "A csomag letöltése sikertelen, ellenõrizze az internetes csatlakozását"
    sysCaptions_admintools_languages(9) = "A %(var1) csomag nem található a szerveren"
    
    sysCaptions_admintools_languages(10) = "Sikeres letöltés: %(var1)"
    sysCaptions_admintools_languages(11) = ""
    sysCaptions_admintools_languages(12) = ""
    sysCaptions_admintools_languages(13) = "Csatlakozás a kiszolgálóhoz"
    sysCaptions_admintools_languages(14) = "Sikeres csatlakozás"
    sysCaptions_admintools_languages(15) = "Csomag"
    sysCaptions_admintools_languages(16) = ""
    sysCaptions_admintools_languages(17) = ""
    sysCaptions_admintools_languages(18) = ""
    sysCaptions_admintools_languages(19) = ""
    
    '***********************************************************************************************
    '*** warning hungarian
    '***********************************************************************************************
    sysCaptions_admintools_warning(1) = "Nincs meg a rendszer inicializáló fájl!"
    sysCaptions_admintools_warning(2) = "Már fut a program!"
    sysCaptions_admintools_warning(3) = ""
    
    '***********************************************************************************************
    '*** expression hungarian
    '***********************************************************************************************
    sysCaptions_admintools_expression(1) = "Program"
    sysCaptions_admintools_expression(2) = "Közös"
    sysCaptions_admintools_expression(3) = "Profilok"
    sysCaptions_admintools_expression(4) = "Elérési utak beállítása"
    sysCaptions_admintools_expression(5) = "Mappa tallózása"
    sysCaptions_admintools_expression(6) = "Beírás kézzel"
    sysCaptions_admintools_expression(7) = "Hanganyag mappák beállítása a közös mappa alapján"
    sysCaptions_admintools_expression(8) = "Helyi lejátsz."
    sysCaptions_admintools_expression(9) = ""
    
    sysCaptions_admintools_expression(10) = "Helyi lejátszás nincs engedélyezve"
    sysCaptions_admintools_expression(11) = "Helyi lejátszás engedélyezve"
    
    sysCaptions_admintools_expression(12) = "Új rádió profil"
    sysCaptions_admintools_expression(13) = "Nevezze el az új rádió profilt!"
    
    sysCaptions_admintools_expression(15) = "Figyelõ port"
    sysCaptions_admintools_expression(16) = "MultiChannel üzemmódban látszik"
    
    sysCaptions_admintools_expression(17) = "Ezen a számítógépen"
    sysCaptions_admintools_expression(18) = "Lejátszó program kiválasztása"
    sysCaptions_admintools_expression(19) = "MultiChannel használata"
    
    sysCaptions_admintools_expression(20) = "Belsõ ID"
    sysCaptions_admintools_expression(21) = "OnAir számítógép"
    
    sysCaptions_admintools_expression(22) = "Letöltött nyelvek"
    sysCaptions_admintools_expression(23) = "Nyelvek letöltése"
    sysCaptions_admintools_expression(24) = "Alapértelmezett nyelv"
    sysCaptions_admintools_expression(25) = "%(var1) beállítása alapértelmezett nyelvként"
    sysCaptions_admintools_expression(26) = "Tételek száma"
    sysCaptions_admintools_expression(27) = ""
    sysCaptions_admintools_expression(28) = ""
    sysCaptions_admintools_expression(29) = ""
    
    sysCaptions_admintools_expression(30) = "Betûméret"
    sysCaptions_admintools_expression(31) = "Ez a számítógép"
    sysCaptions_admintools_expression(32) = "A beállítások hiányzanak"
    sysCaptions_admintools_expression(33) = "Közös beállítások"
    sysCaptions_admintools_expression(34) = "Betûtípus"
    
    sysCaptions_admintools_expression(35) = "Napló bezárása"
    
    
    '***********************************************************************************************
    '*** question hungarian
    '***********************************************************************************************
    sysCaptions_admintools_question(1) = "Készít új rádió profilt?"
    sysCaptions_admintools_question(2) = "Indítsam a nyelvek letöltését?"
    sysCaptions_admintools_question(3) = "Hiányzanak a nyelvi csomagok, indítsam a letöltést?"
    sysCaptions_admintools_question(4) = ""
    sysCaptions_admintools_question(5) = ""
    sysCaptions_admintools_question(6) = ""
    sysCaptions_admintools_question(7) = ""
    sysCaptions_admintools_question(8) = ""
    sysCaptions_admintools_question(9) = ""
    
    sysCaptions_admintools_question(10) = ""
    
    
    

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageAdmintools_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_AdminTools()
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
                Case "adm_nws"
                    If thisID <= UBound(sysCaptions_admintools_news) Then sysCaptions_admintools_news(thisID) = xmlLanguageArray_Text(i)
                Case "adm_ads"
                    If thisID <= UBound(sysCaptions_admintools_commercials) Then sysCaptions_admintools_commercials(thisID) = xmlLanguageArray_Text(i)
                Case "adm_uac"
                    If thisID <= UBound(sysCaptions_admintools_uac) Then sysCaptions_admintools_uac(thisID) = xmlLanguageArray_Text(i)
                Case "adm_pla"
                    If thisID <= UBound(sysCaptions_admintools_player) Then sysCaptions_admintools_player(thisID) = xmlLanguageArray_Text(i)
                Case "adm_rep"
                    If thisID <= UBound(sysCaptions_admintools_reporter) Then sysCaptions_admintools_reporter(thisID) = xmlLanguageArray_Text(i)
                
                Case "adm_rec"
                    If thisID <= UBound(sysCaptions_admintools_recorder) Then sysCaptions_admintools_recorder(thisID) = xmlLanguageArray_Text(i)
                Case "adm_srf"
                    If thisID <= UBound(sysCaptions_admintools_surfer) Then sysCaptions_admintools_surfer(thisID) = xmlLanguageArray_Text(i)
                Case "adm_swi"
                    If thisID <= UBound(sysCaptions_admintools_switchout) Then sysCaptions_admintools_switchout(thisID) = xmlLanguageArray_Text(i)
                Case "adm_rds"
                    If thisID <= UBound(sysCaptions_admintools_rds) Then sysCaptions_admintools_rds(thisID) = xmlLanguageArray_Text(i)
                Case "adm_nme"
                    If thisID <= UBound(sysCaptions_admintools_newmedia) Then sysCaptions_admintools_newmedia(thisID) = xmlLanguageArray_Text(i)
            
                
                
                Case "adm_log"
                    If thisID <= UBound(sysCaptions_admintools_log) Then sysCaptions_admintools_log(thisID) = xmlLanguageArray_Text(i)
                Case "adm_ver"
                    If thisID <= UBound(sysCaptions_admintools_versions) Then sysCaptions_admintools_versions(thisID) = xmlLanguageArray_Text(i)

                Case "adm_wrn"
                    If thisID <= UBound(sysCaptions_admintools_warning) Then sysCaptions_admintools_warning(thisID) = xmlLanguageArray_Text(i)
                Case "adm_qst"
                    If thisID <= UBound(sysCaptions_admintools_question) Then sysCaptions_admintools_question(thisID) = xmlLanguageArray_Text(i)
                Case "adm_exp"
                    If thisID <= UBound(sysCaptions_admintools_expression) Then sysCaptions_admintools_expression(thisID) = xmlLanguageArray_Text(i)
                Case "adm_jbs"
                    If thisID <= UBound(sysCaptions_admintools_jobs) Then sysCaptions_admintools_jobs(thisID) = xmlLanguageArray_Text(i)
                Case "adm_lng"
                    If thisID <= UBound(sysCaptions_admintools_languages) Then sysCaptions_admintools_languages(thisID) = xmlLanguageArray_Text(i)

            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_AdminTools: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
