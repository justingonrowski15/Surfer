Attribute VB_Name = "modCommon_Internationalisation_UAC"
Option Explicit

Public sysCap_Perm_01_AdminTools(30) As String
Public sysCap_Perm_02_Player(30) As String
Public sysCap_Perm_03_PlaylistEditor(30) As String
Public sysCap_Perm_04_Surfer(30) As String
Public sysCap_Perm_05_StationCheck(30) As String
Public sysCap_Perm_06_MusicScheduler(30) As String
Public sysCap_Perm_07_NewMedia(30) As String
Public sysCap_Perm_08_Commercials(40) As String
Public sysCap_Perm_09_News(30) As String
Public sysCap_Perm_10_SimpleCLX(30) As String
Public sysCap_Perm_11_Reporter(30) As String
Public sysCap_Perm_11_12_MAM(70) As String

Public Sub selLanguagePermission_Concat()
On Error GoTo ErrorHandler
    
    sysCap_Perm_04_Surfer(2) = sysCaptions_common_expression(64) '"SoundBrowser"
    sysCap_Perm_04_Surfer(3) = sysCaptions_common_expression(64) & ": " & sysCaptions_common_expression(30) '": " & ' "SoundBrowser: Dalok"
    sysCap_Perm_04_Surfer(4) = sysCaptions_common_expression(64) & ": " & sysCaptions_common_expression(31) ' "SoundBrowser: Szignálok"
    sysCap_Perm_04_Surfer(5) = sysCaptions_common_expression(64) & ": " & sysCaptions_common_expression(32) ' "SoundBrowser: Wavok"
    sysCap_Perm_04_Surfer(6) = sysCaptions_common_expression(64) & ": " & sysCaptions_common_expression(33) ' "SoundBrowser: CLX"
    sysCap_Perm_04_Surfer(7) = sysCaptions_common_expression(64) & ": " & sysCaptions_common_expression(34) ' "SoundBrowser: Voice"
    
    sysCap_Perm_11_12_MAM(2) = sysCaptions_common_expression(71) & ": " & sysCaptions_common_expression(30) '"MAM: Dalok"
    sysCap_Perm_11_12_MAM(3) = sysCaptions_common_expression(71) & ": " & sysCaptions_common_expression(31) '"MAM: Szignálok"
    sysCap_Perm_11_12_MAM(4) = sysCaptions_common_expression(71) & ": " & sysCaptions_common_expression(33) '"MAM: CLX"
    sysCap_Perm_11_12_MAM(5) = sysCaptions_common_expression(71) & ": " & sysCaptions_common_expression(34) '"MAM: Voice"
    sysCap_Perm_11_12_MAM(6) = sysCaptions_common_expression(71) & ": " & sysCaptions_common_expression(50) '"MAM: Reklámok"
    
    sysCap_Perm_11_12_MAM(10) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(31) '"Dalok: Alap adatok"
    
    sysCap_Perm_11_12_MAM(11) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(33) '"Dalok: Tartalom"
    sysCap_Perm_11_12_MAM(12) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(34) '"Dalok: MSM"
    sysCap_Perm_11_12_MAM(13) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(35) '"Dalok: Gyártás"
    sysCap_Perm_11_12_MAM(14) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(36) '"Dalok: Sugárzások"
    sysCap_Perm_11_12_MAM(15) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(37) '"Dalok: Kapcsolat"
    sysCap_Perm_11_12_MAM(16) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(38) '"Dalok: Megjegyzés"
    sysCap_Perm_11_12_MAM(17) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(32) '"Dalok: Tulajdonságok"
    sysCap_Perm_11_12_MAM(18) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(256) '"Dalok: Kategóriák szerkesztése"
    sysCap_Perm_11_12_MAM(19) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(40) '"Dalok: Cue pontok"
    sysCap_Perm_11_12_MAM(20) = sysCaptions_common_expression(30) & ": " & sysCaptions_common_metadata(41) '"Dalok: Trash kezelés"
    
    sysCap_Perm_11_12_MAM(21) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(31) '"Szignálok: Alap adatok"
    sysCap_Perm_11_12_MAM(22) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(33) '"Szignálok: Tartalom"
    sysCap_Perm_11_12_MAM(23) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(34) '"Szignálok: MSM"
    sysCap_Perm_11_12_MAM(24) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(35) '"Szignálok: Gyártás"
    sysCap_Perm_11_12_MAM(25) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(36) '"Szignálok: Sugárzások"
    sysCap_Perm_11_12_MAM(26) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(37) '"Szignálok: Kapcsolat"
    sysCap_Perm_11_12_MAM(27) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(38) '"Szignálok: Megjegyzés"
    sysCap_Perm_11_12_MAM(28) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(32) '"Szignálok: Tulajdonságok"
    sysCap_Perm_11_12_MAM(29) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(256) '"Szignálok: Kategóriák szerkesztése"
    sysCap_Perm_11_12_MAM(30) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(40) '"Szignálok: Cue pontok"
    
    sysCap_Perm_11_12_MAM(31) = sysCaptions_common_expression(31) & ": " & sysCaptions_common_metadata(41) '"Szignálok: Trash kezelés"
    sysCap_Perm_11_12_MAM(33) = sysCaptions_common_expression(33) & ": " & sysCaptions_common_metadata(256) '"CLX: Kategóriák szerkesztése"
    
    sysCap_Perm_11_12_MAM(40) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(31) '"Voice: Alap adatok"
    
    sysCap_Perm_11_12_MAM(41) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(33) '"Voice: Tartalom"
    sysCap_Perm_11_12_MAM(42) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(34) '"Voice: MSM"
    sysCap_Perm_11_12_MAM(43) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(35) '"Voice: Gyártás"
    sysCap_Perm_11_12_MAM(44) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(36) '"Voice: Sugárzások"
    sysCap_Perm_11_12_MAM(45) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(37) '"Voice: Kapcsolat"
    sysCap_Perm_11_12_MAM(46) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(38) '"Voice: Megjegyzés"
    sysCap_Perm_11_12_MAM(47) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(32) '"Voice: Tulajdonságok"
    sysCap_Perm_11_12_MAM(48) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(256) '"Voice: Kategóriák szerkesztése"
    sysCap_Perm_11_12_MAM(49) = sysCaptions_common_expression(34) & ": " & sysCaptions_common_metadata(41) '"Voice: Trash kezelés"
    sysCap_Perm_11_12_MAM(50) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(31) '"Reklámok: Alap adatok"
    
    sysCap_Perm_11_12_MAM(51) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(33) '"Reklámok: Tartalom"
    sysCap_Perm_11_12_MAM(52) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(34) '"Reklámok: MSM"
    sysCap_Perm_11_12_MAM(53) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(35) '"Reklámok: Gyártás"
    sysCap_Perm_11_12_MAM(54) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(36) '"Reklámok: Sugárzások"
    sysCap_Perm_11_12_MAM(55) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(37) '"Reklámok: Kapcsolat"
    sysCap_Perm_11_12_MAM(56) = sysCaptions_common_expression(50) & ": " & sysCaptions_common_metadata(38) '"Reklámok: Megjegyzés"

 
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "selLanguagePermission_Concat: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguagePermissions_English()
On Error GoTo ErrorHandler
    
    ' first this
    selLanguagePermission_Concat
    
    ' admintools
    sysCap_Perm_01_AdminTools(2) = "Path settings"
    sysCap_Perm_01_AdminTools(3) = "*Rádió adatainak szerkesztése"
    sysCap_Perm_01_AdminTools(4) = "User Access Control"
    sysCap_Perm_01_AdminTools(5) = "Commercials settings"
    sysCap_Perm_01_AdminTools(6) = "News settings"
    sysCap_Perm_01_AdminTools(7) = "Player settings"
    sysCap_Perm_01_AdminTools(8) = "Reporter settings"
    sysCap_Perm_01_AdminTools(9) = "RDS settings"
    sysCap_Perm_01_AdminTools(10) = "SwitchOut settings"
    sysCap_Perm_01_AdminTools(11) = "View log"
    sysCap_Perm_01_AdminTools(12) = "Synchronization tasks"
    sysCap_Perm_01_AdminTools(13) = "Synchronization application"
    sysCap_Perm_01_AdminTools(14) = "View versions"
    sysCap_Perm_01_AdminTools(15) = "Recording mode settings"
    sysCap_Perm_01_AdminTools(16) = "Surfer settings"
    sysCap_Perm_01_AdminTools(17) = "NewMedia settings"
    sysCap_Perm_01_AdminTools(18) = "Media Asset Management"
    sysCap_Perm_01_AdminTools(19) = "Voice recoder settings"
    sysCap_Perm_01_AdminTools(20) = "SimpleCLX settings"
    
    ' musicscheduler
    sysCap_Perm_06_MusicScheduler(3) = "Categorization: songs"
    sysCap_Perm_06_MusicScheduler(4) = "Categorization: jingles"

    'commercials
    sysCap_Perm_08_Commercials(4) = "*Hanganyagok hozzáadása MAM-ban"
    sysCap_Perm_08_Commercials(6) = "*Törzs adatbázis"
    sysCap_Perm_08_Commercials(10) = "Commercials dispo: edit single day"
    sysCap_Perm_08_Commercials(11) = "Commercials dispo: in interval"
    sysCap_Perm_08_Commercials(12) = "Commercials dispo: auto dispo in interval"
    sysCap_Perm_08_Commercials(20) = "Template settings"
    sysCap_Perm_08_Commercials(21) = "Invoicing"
    sysCap_Perm_08_Commercials(24) = "Invoice settings"
    sysCap_Perm_08_Commercials(31) = "Framework contracts"

    ' news
    sysCap_Perm_09_News(2) = "News list"
    sysCap_Perm_09_News(4) = "Edit news"
    sysCap_Perm_09_News(5) = "Edit news blocks"
    sysCap_Perm_09_News(7) = "Read news"
    sysCap_Perm_09_News(8) = "Voice list"

    'simpleclx
    sysCap_Perm_10_SimpleCLX(2) = "Edit CLX blocks"
    sysCap_Perm_10_SimpleCLX(3) = "Export CLX blocks"
    sysCap_Perm_10_SimpleCLX(4) = "Export settings"
    sysCap_Perm_10_SimpleCLX(5) = "DATA-WAV settings of CLX blocks"
    sysCap_Perm_10_SimpleCLX(6) = "CLX and WAV import"
    sysCap_Perm_10_SimpleCLX(7) = "CLX import start/stop"
    sysCap_Perm_10_SimpleCLX(8) = "WAV import start/stop"
    sysCap_Perm_10_SimpleCLX(9) = "Import settings"
    
    sysCap_Perm_11_12_MAM(32) = "*CLX: Alapadatok és tulajdonságok"

    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguagePermissions_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguagePermissions_Hungarian()
On Error GoTo ErrorHandler
    
    ' first this
    selLanguagePermission_Concat
    
    ' admintools
    sysCap_Perm_01_AdminTools(2) = "Elérési utak szerkesztése"
    sysCap_Perm_01_AdminTools(3) = "Rádió adatainak szerkesztése"
    sysCap_Perm_01_AdminTools(4) = "Felhasználók adatainak szerkesztése"
    sysCap_Perm_01_AdminTools(5) = "Commercials beállítások"
    sysCap_Perm_01_AdminTools(6) = "News beállítások"
    sysCap_Perm_01_AdminTools(7) = "Player beállítások"
    sysCap_Perm_01_AdminTools(8) = "Reporter beállítások"
    sysCap_Perm_01_AdminTools(9) = "RDS beállítások"
    sysCap_Perm_01_AdminTools(10) = "SwitchOut beállítások"
    sysCap_Perm_01_AdminTools(11) = "Naplók megtekintése"
    sysCap_Perm_01_AdminTools(12) = "Szinkronizálási feladatok szerkesztése"
    sysCap_Perm_01_AdminTools(13) = "Szinkronizáló program"
    sysCap_Perm_01_AdminTools(14) = "Verziók megtekintése"
    sysCap_Perm_01_AdminTools(15) = "Üzemmód beállítása"
    sysCap_Perm_01_AdminTools(16) = "Surfer beállítások"
    sysCap_Perm_01_AdminTools(17) = "NewMedia beállítások"
    sysCap_Perm_01_AdminTools(18) = "Media Asset Management"
    sysCap_Perm_01_AdminTools(19) = "Voice recoder beállítások"
    sysCap_Perm_01_AdminTools(20) = "SimpleCLX beállítások"
    
    ' musicscheduler
    sysCap_Perm_06_MusicScheduler(3) = "Kategorizálás: dalok"
    sysCap_Perm_06_MusicScheduler(4) = "Kategorizálás: szignálok"

    'commercials
    sysCap_Perm_08_Commercials(4) = "Hanganyagok hozzáadása MAM-ban"
    sysCap_Perm_08_Commercials(6) = "Törzs adatbázis"
    sysCap_Perm_08_Commercials(10) = "Reklám diszpó: egy nap szerkesztése"
    sysCap_Perm_08_Commercials(11) = "Reklám diszpó: intervallumban"
    sysCap_Perm_08_Commercials(12) = "Reklám diszpó: auto dispó intervallumban"
    sysCap_Perm_08_Commercials(20) = "Sablon beállítások"
    sysCap_Perm_08_Commercials(21) = "Számlázás"
    sysCap_Perm_08_Commercials(24) = "Számla beállítások"
    sysCap_Perm_08_Commercials(31) = "Keretszerzõdések"

    ' news
    sysCap_Perm_09_News(2) = "Hírek lista"
    sysCap_Perm_09_News(4) = "Hírek szerkesztése"
    sysCap_Perm_09_News(5) = "Hírblokkok szerkeszése"
    sysCap_Perm_09_News(7) = "Hírek felolvasása"
    sysCap_Perm_09_News(8) = "Voice lista"

    'simpleclx
    sysCap_Perm_10_SimpleCLX(2) = "CLX blokkok szerkesztése"
    sysCap_Perm_10_SimpleCLX(3) = "CLX blokkok exportálása"
    sysCap_Perm_10_SimpleCLX(4) = "Export beállítások"
    sysCap_Perm_10_SimpleCLX(5) = "CLX blokkok DATA-WAV beállítása"
    sysCap_Perm_10_SimpleCLX(6) = "CLX és WAV import"
    sysCap_Perm_10_SimpleCLX(7) = "CLX import start/stop"
    sysCap_Perm_10_SimpleCLX(8) = "WAV import start/stop"
    sysCap_Perm_10_SimpleCLX(9) = "Import beállítások"
    
    'mam
    sysCap_Perm_11_12_MAM(32) = "CLX: Alapadatok és tulajdonságok"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguagePermissions_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub fetchLanguageArray_UAC()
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
                Case "uac_adm"
                    If thisID <= UBound(sysCap_Perm_01_AdminTools) Then sysCap_Perm_01_AdminTools(thisID) = xmlLanguageArray_Text(i)
                Case "uac_pla"
                    If thisID <= UBound(sysCap_Perm_02_Player) Then sysCap_Perm_02_Player(thisID) = xmlLanguageArray_Text(i)
                Case "uac_edi"
                    If thisID <= UBound(sysCap_Perm_03_PlaylistEditor) Then sysCap_Perm_03_PlaylistEditor(thisID) = xmlLanguageArray_Text(i)
                Case "uac_sur"
                    If thisID <= UBound(sysCap_Perm_04_Surfer) Then sysCap_Perm_04_Surfer(thisID) = xmlLanguageArray_Text(i)
                Case "uac_sta"
                    If thisID <= UBound(sysCap_Perm_05_StationCheck) Then sysCap_Perm_05_StationCheck(thisID) = xmlLanguageArray_Text(i)
                Case "uac_mus"
                    If thisID <= UBound(sysCap_Perm_06_MusicScheduler) Then sysCap_Perm_06_MusicScheduler(thisID) = xmlLanguageArray_Text(i)
                Case "uac_nme"
                    If thisID <= UBound(sysCap_Perm_07_NewMedia) Then sysCap_Perm_07_NewMedia(thisID) = xmlLanguageArray_Text(i)
                Case "uac_ads"
                    If thisID <= UBound(sysCap_Perm_08_Commercials) Then sysCap_Perm_08_Commercials(thisID) = xmlLanguageArray_Text(i)
                Case "uac_nws"
                    If thisID <= UBound(sysCap_Perm_09_News) Then sysCap_Perm_09_News(thisID) = xmlLanguageArray_Text(i)
                Case "uac_scx"
                    If thisID <= UBound(sysCap_Perm_10_SimpleCLX) Then sysCap_Perm_10_SimpleCLX(thisID) = xmlLanguageArray_Text(i)
                Case "uac_rep"
                    If thisID <= UBound(sysCap_Perm_11_Reporter) Then sysCap_Perm_11_Reporter(thisID) = xmlLanguageArray_Text(i)
                Case "uac_mam"
                    If thisID <= UBound(sysCap_Perm_11_12_MAM) Then sysCap_Perm_11_12_MAM(thisID) = xmlLanguageArray_Text(i)

            End Select
        Next i
    End If

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_MetaData: " & Err.Number)
    Resume ExitFromSub
End Sub
