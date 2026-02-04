Attribute VB_Name = "modComUsers_Permissions_Common"
Option Explicit

' this is used in application itself:

Public appPermission_code() As String
Public appPermission_type() As String
Public appPermission_value() As String


Public permission_ordr_01_AdminTools(20) As Integer
Public permission_code_01_AdminTools(20) As String
Public permission_task_01_AdminTools(20) As String
Public permission_type_01_AdminTools(20) As String

Public permission_ordr_02_Player(20) As Integer
Public permission_code_02_Player(20) As String
Public permission_task_02_Player(20) As String
Public permission_type_02_Player(20) As String

Public permission_ordr_03_PlaylistEditor(20) As Integer
Public permission_code_03_PlaylistEditor(20) As String
Public permission_task_03_PlaylistEditor(20) As String
Public permission_type_03_PlaylistEditor(20) As String

Public permission_ordr_04_Surfer(20) As Integer
Public permission_code_04_Surfer(20) As String
Public permission_task_04_Surfer(20) As String
Public permission_type_04_Surfer(20) As String

Public permission_ordr_05_StationCheck(20) As Integer
Public permission_code_05_StationCheck(20) As String
Public permission_task_05_StationCheck(20) As String
Public permission_type_05_StationCheck(20) As String

Public permission_ordr_06_MusicScheduler(20) As Integer
Public permission_code_06_MusicScheduler(20) As String
Public permission_task_06_MusicScheduler(20) As String
Public permission_type_06_MusicScheduler(20) As String

Public permission_ordr_07_NewMedia(20) As Integer
Public permission_code_07_NewMedia(20) As String
Public permission_task_07_NewMedia(20) As String
Public permission_type_07_NewMedia(20) As String

Public permission_ordr_08_Commercials(40) As Integer
Public permission_code_08_Commercials(40) As String
Public permission_task_08_Commercials(40) As String
Public permission_type_08_Commercials(40) As String
       
Public permission_ordr_09_News(20) As String
Public permission_code_09_News(20) As String
Public permission_task_09_News(20) As String
Public permission_type_09_News(20) As String

Public permission_ordr_10_SimpleCLX(20) As String
Public permission_code_10_SimpleCLX(20) As String
Public permission_task_10_SimpleCLX(20) As String
Public permission_type_10_SimpleCLX(20) As String

Public permission_ordr_11_Reporter(20) As String
Public permission_code_11_Reporter(20) As String
Public permission_task_11_Reporter(20) As String
Public permission_type_11_Reporter(20) As String

Public permission_ordr_12_Mam(60) As String
Public permission_code_12_Mam(60) As String
Public permission_task_12_Mam(60) As String
Public permission_type_12_Mam(60) As String


Public appLogActionTypeArray(20) As String
Public appLogActionEventArray(50) As String




Public Sub addThisPermissionTask(appID As Integer, order As Integer, taskID As Integer, taskCode As String, taskTitle As String, taskType As String)
On Error GoTo ErrorHandler
    
    Select Case appID
        Case 1
            If Len(permission_code_01_AdminTools(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use admintools: " & "ID: " & taskID & " code: " & permission_code_01_AdminTools(taskID)
            End If
            
            permission_ordr_01_AdminTools(taskID) = order
            permission_code_01_AdminTools(taskID) = taskCode
            permission_task_01_AdminTools(taskID) = taskTitle
            permission_type_01_AdminTools(taskID) = taskType
        Case 2
            If Len(permission_code_02_Player(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use player: " & "ID: " & taskID & " code: " & permission_code_02_Player(taskID)
            End If
            
            permission_ordr_02_Player(taskID) = order
            permission_code_02_Player(taskID) = taskCode
            permission_task_02_Player(taskID) = taskTitle
            permission_type_02_Player(taskID) = taskType
        Case 3
            If Len(permission_code_03_PlaylistEditor(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use playlisteditor: " & "ID: " & taskID & " code: " & permission_code_03_PlaylistEditor(taskID)
            End If
            
            permission_ordr_03_PlaylistEditor(taskID) = order
            permission_code_03_PlaylistEditor(taskID) = taskCode
            permission_task_03_PlaylistEditor(taskID) = taskTitle
            permission_type_03_PlaylistEditor(taskID) = taskType
        Case 4
            If Len(permission_code_04_Surfer(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use surfer: " & "ID: " & taskID & " code: " & permission_code_04_Surfer(taskID)
            End If
            
            permission_ordr_04_Surfer(taskID) = order
            permission_code_04_Surfer(taskID) = taskCode
            permission_task_04_Surfer(taskID) = taskTitle
            permission_type_04_Surfer(taskID) = taskType
        Case 5
            If Len(permission_code_05_StationCheck(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use stationcheck: " & "ID: " & taskID & " code: " & permission_code_05_StationCheck(taskID)
            End If
            
            permission_ordr_05_StationCheck(taskID) = order
            permission_code_05_StationCheck(taskID) = taskCode
            permission_task_05_StationCheck(taskID) = taskTitle
            permission_type_05_StationCheck(taskID) = taskType
        Case 6
            If Len(permission_code_06_MusicScheduler(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use musicscheduler: " & "ID: " & taskID & " code: " & permission_code_06_MusicScheduler(taskID)
            End If
            
            permission_ordr_06_MusicScheduler(taskID) = order
            permission_code_06_MusicScheduler(taskID) = taskCode
            permission_task_06_MusicScheduler(taskID) = taskTitle
            permission_type_06_MusicScheduler(taskID) = taskType
        Case 7
            If Len(permission_code_07_NewMedia(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use newmedia: " & "ID: " & taskID & " code: " & permission_code_07_NewMedia(taskID)
            End If
            
            permission_ordr_07_NewMedia(taskID) = order
            permission_code_07_NewMedia(taskID) = taskCode
            permission_task_07_NewMedia(taskID) = taskTitle
            permission_type_07_NewMedia(taskID) = taskType
        Case 8
            If Len(permission_code_08_Commercials(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use commercials: " & "ID: " & taskID & " code: " & permission_code_08_Commercials(taskID)
            End If
            
            permission_ordr_08_Commercials(taskID) = order
            permission_code_08_Commercials(taskID) = taskCode
            permission_task_08_Commercials(taskID) = taskTitle
            permission_type_08_Commercials(taskID) = taskType
        Case 9
            If Len(permission_code_09_News(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use news: " & "ID: " & taskID & " code: " & permission_code_09_News(taskID)
            End If
            
            permission_ordr_09_News(taskID) = order
            permission_code_09_News(taskID) = taskCode
            permission_task_09_News(taskID) = taskTitle
            permission_type_09_News(taskID) = taskType
        Case 10
            If Len(permission_code_10_SimpleCLX(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use simpleclx: " & "ID: " & taskID & " code: " & permission_code_10_SimpleCLX(taskID)
            End If
        
            permission_ordr_10_SimpleCLX(taskID) = order
            permission_code_10_SimpleCLX(taskID) = taskCode
            permission_task_10_SimpleCLX(taskID) = taskTitle
            permission_type_10_SimpleCLX(taskID) = taskType
            
        Case 11
            If Len(permission_code_11_Reporter(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use reporter: " & "ID: " & taskID & " code: " & permission_code_11_Reporter(taskID)
            End If
            
            permission_ordr_11_Reporter(taskID) = order
            permission_code_11_Reporter(taskID) = taskCode
            permission_task_11_Reporter(taskID) = taskTitle
            permission_type_11_Reporter(taskID) = taskType
        
        Case 12
            If Len(permission_code_12_Mam(taskID)) > 0 Then
                If App.LogMode = 0 Then MsgBox "Already in use mam: " & "ID: " & taskID & " code: " & permission_code_12_Mam(taskID)
            End If
            
            permission_ordr_12_Mam(taskID) = order
            permission_code_12_Mam(taskID) = taskCode
            permission_task_12_Mam(taskID) = taskTitle
            permission_type_12_Mam(taskID) = taskType
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addThisPermissionTask: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub fillAppLogActionTypeArray()
On Error GoTo ErrorHandler

    appLogActionTypeArray(1) = "login"
    appLogActionTypeArray(2) = "settings"
    appLogActionTypeArray(3) = "editing"
    appLogActionTypeArray(4) = "program"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillAppLogActionTypeArray: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub fillAppLogActionEventArray()
On Error GoTo ErrorHandler

    appLogActionEventArray(1) = "program indítása"
    appLogActionEventArray(2) = "sikeres azonosítás"
    appLogActionEventArray(3) = "program elindult"
    appLogActionEventArray(4) = "kilépés"
    
    appLogActionEventArray(5) = "megnyitás"
    appLogActionEventArray(6) = "bezárás"
    
    appLogActionEventArray(7) = "sikertelen azonosítás"
    appLogActionEventArray(8) = "kilépés" ' without user
    
    
    appLogActionEventArray(10) = "megnyitás"
    appLogActionEventArray(11) = "új hozzáadása"
    appLogActionEventArray(12) = "módosítás"
    appLogActionEventArray(13) = "törlés"
    appLogActionEventArray(14) = "belehallgatás"
    appLogActionEventArray(15) = "listázás"
    
    appLogActionEventArray(16) = "mentés"
    appLogActionEventArray(17) = "létezõ felülírása"
    appLogActionEventArray(18) = "tétel törlése"
    appLogActionEventArray(19) = "új tétel hozzáadása"
    appLogActionEventArray(20) = "sikertelen megnyitás"
    appLogActionEventArray(21) = "új létrehozása"
    appLogActionEventArray(22) = "külsõ selector fájl importálása"
    
    appLogActionEventArray(23) = "belehallgatás"
    appLogActionEventArray(24) = "belehallgatás stop"
    
    appLogActionEventArray(25) = "felvétel készítése"
    appLogActionEventArray(26) = "bezár"
    appLogActionEventArray(27) = "bezár és lakat"
    
    appLogActionEventArray(28) = "mentés másként"
    
    appLogActionEventArray(30) = "távoli kijelentkeztetés"
    
    appLogActionEventArray(31) = "indítás"
    appLogActionEventArray(32) = "leállítás"
    appLogActionEventArray(33) = "automatikus indítás"
    
    appLogActionEventArray(35) = "új blokk hozzáadása"
    appLogActionEventArray(36) = "blokk módosítása"
    appLogActionEventArray(37) = "blokk törlése"
    
    appLogActionEventArray(40) = "diszpó megnyitása"
    appLogActionEventArray(41) = "diszpó bezárása"
    appLogActionEventArray(42) = "diszpó sorrend módosítása"
    appLogActionEventArray(43) = "diszpó mentése"
    
    appLogActionEventArray(44) = "intervallum módosítása"
    
    appLogActionEventArray(48) = "hanganyag exportálása"
    appLogActionEventArray(49) = "törölt elemek"
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillAppLogActionEventArray: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub addTasksToPermissions_01_AdminTools()
On Error GoTo ErrorHandler
    'vis, ope, mod, new, del, air
    
    
    
    addThisPermissionTask 1, 1, 1, "prg", "Program: Admintools", "V"
    addThisPermissionTask 1, 2, 2, "adm_path", sysCap_Perm_01_AdminTools(2), "VM" '"Elérési utak szerkesztése"
    addThisPermissionTask 1, 3, 3, "adm_radiodata", sysCap_Perm_01_AdminTools(3), "VMND" '"Rádió adatainak szerkesztése"
    addThisPermissionTask 1, 4, 4, "adm_users", sysCap_Perm_01_AdminTools(4), "VOMND" '"Felhasználók adatainak szerkesztése"
    addThisPermissionTask 1, 5, 5, "adm_commercials", sysCap_Perm_01_AdminTools(5), "VMD" '"Commercials beállítások"
    addThisPermissionTask 1, 6, 6, "adm_news", sysCap_Perm_01_AdminTools(6), "VMND" '"News beállítások"
    addThisPermissionTask 1, 7, 7, "adm_player", sysCap_Perm_01_AdminTools(7), "VM" '"Player beállítások"
    addThisPermissionTask 1, 8, 8, "adm_reporter", sysCap_Perm_01_AdminTools(8), "VMD" '"Reporter beállítások"
    addThisPermissionTask 1, 9, 9, "adm_rds", sysCap_Perm_01_AdminTools(9), "VM" '"RDS beállítások"
    addThisPermissionTask 1, 10, 10, "adm_switchout", sysCap_Perm_01_AdminTools(10), "VM"  '"SwitchOut beállítások"
    addThisPermissionTask 1, 11, 11, "adm_log", sysCap_Perm_01_AdminTools(11), "V" '"Naplók megtekintése"
    addThisPermissionTask 1, 12, 12, "adm_archiving", sysCap_Perm_01_AdminTools(12), "VMD" '"Szinkronizálási feladatok szerkesztése"
    addThisPermissionTask 1, 13, 13, "adm_syncprogram", sysCap_Perm_01_AdminTools(13), "VMD" '"Szinkronizáló program"
    addThisPermissionTask 1, 14, 14, "adm_version", sysCap_Perm_01_AdminTools(14), "V" '"Verziók megtekintése"
    addThisPermissionTask 1, 15, 15, "adm_mode", sysCap_Perm_01_AdminTools(15), "VM" '"Üzemmód beállítása"
    addThisPermissionTask 1, 16, 16, "adm_surfer", sysCap_Perm_01_AdminTools(16), "VM" '"Surfer beállítások"
    addThisPermissionTask 1, 17, 17, "adm_newmedia", sysCap_Perm_01_AdminTools(17), "VM" '"NewMedia beállítások"
    addThisPermissionTask 1, 18, 18, "adm_mam", sysCap_Perm_01_AdminTools(18), "VM" '"Media Asset Manager"
    addThisPermissionTask 1, 19, 19, "adm_voicerecorder", sysCap_Perm_01_AdminTools(19), "VM" '"Voice recoder beállítások"
    addThisPermissionTask 1, 20, 20, "adm_simpleclx", sysCap_Perm_01_AdminTools(20), "VM" '"SimpleClx beállítások"

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_01_AdminTools: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_02_Player()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 2, 1, 1, "prg", "Program: Player", "V" '
    addThisPermissionTask 2, 2, 2, "ply_playlist", sysCaptions_common_expression(57), "VOMDA" '"Mûsorlista"
    addThisPermissionTask 2, 3, 3, "ply_settings", sysCaptions_common_metadata(159), "VM" '"Beállítások"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_02_Player: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_03_PlaylistEditor()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 3, 1, 1, "prg", "Program: PlaylistEditor", "V" '
    addThisPermissionTask 3, 2, 2, "ped_playlist", sysCaptions_common_expression(57), "V" '"Mûsorlista"
    addThisPermissionTask 3, 3, 3, "ped_templates", sysCaptions_common_expression(166), "V" '"Mûsorsablonok"
    addThisPermissionTask 3, 4, 4, "ped_importexport", sysCaptions_common_expression(59), "V" '"Importálás"
    addThisPermissionTask 3, 5, 5, "ped_view", sysCaptions_common_expression(60), "V" '"Nézet"
    addThisPermissionTask 3, 6, 6, "ped_windows", sysCaptions_common_expression(61), "V" '"Ablakok"
    addThisPermissionTask 3, 7, 7, "ped_maintenance", sysCaptions_common_expression(62), "V" '"Karbantartás"
    addThisPermissionTask 3, 8, 8, "ped_log", sysCaptions_common_expression(63), "V" '"Naplók"
    'addThisPermissionTask 3, 8, 8, "ped_statistics", "Statisztikák", "V"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_03_PlaylistEditor: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_04_Surfer()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 4, 1, 1, "prg", "Program: Surfer", "V" '
    addThisPermissionTask 4, 2, 2, "sur_browser", sysCap_Perm_04_Surfer(2), "V" '"SoundBrowser"
    addThisPermissionTask 4, 3, 3, "sur_browser-songs", sysCap_Perm_04_Surfer(3), "VOMNDA" '"SoundBrowser: Dalok"
    addThisPermissionTask 4, 4, 4, "sur_browser-jingles", sysCap_Perm_04_Surfer(4), "VOMNDA" '"SoundBrowser: Szignálok"
    addThisPermissionTask 4, 5, 5, "sur_browser-wav", sysCap_Perm_04_Surfer(5), "VOMNA" '"SoundBrowser: Wavok"
    addThisPermissionTask 4, 6, 6, "sur_browser-clx", sysCap_Perm_04_Surfer(6), "VOMNDA" '"SoundBrowser: CLX"
    addThisPermissionTask 4, 7, 7, "sur_browser-voice", sysCap_Perm_04_Surfer(7), "VOMNDA" '"SoundBrowser: Voice"
    
    addThisPermissionTask 4, 8, 8, "sur_fadeeditor", sysCaptions_common_expression(65), "V" '"Fade Editor"
    addThisPermissionTask 4, 9, 9, "sur_jinglepalette", sysCaptions_common_expression(66), "VOMNDA" '"Jingle paletta"
    addThisPermissionTask 4, 10, 10, "sur_voiceeditor", sysCaptions_common_expression(67), "VOMND" '"Voice editor"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_04_Surfer: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub addTasksToPermissions_05_StationCheck()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 5, 1, 1, "prg", "Program: StationCheck", "V" '
    addThisPermissionTask 5, 2, 2, "sta_settings", sysCaptions_common_metadata(159), "V" '"Beállítások"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_05_StationCheck: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_06_MusicScheduler()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 6, 1, 1, "prg", "Program: MusicScheduler", "V" '
    addThisPermissionTask 6, 2, 2, "mus_settings", sysCaptions_common_expression(68), "VOMND" '"Zenei struktúrák"
    addThisPermissionTask 6, 3, 3, "mus_songs", sysCap_Perm_06_MusicScheduler(3), "VOMND" '"Kategorizálás: dalok"
    addThisPermissionTask 6, 4, 4, "mus_jingles", sysCap_Perm_06_MusicScheduler(4), "VOMND" '"Kategorizálás: szignálok"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_06_MusicScheduler: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_07_NewMedia()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 7, 1, 1, "prg", "Program: NewMedia", "V"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_07_NewMedia: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_08_Commercials()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 8, 1, 1, "prg", "Program: Commercials", "V" '
    addThisPermissionTask 8, 2, 2, "com_orders", sysCaptions_common_expression(69), "V" '"Megrendelések"
    addThisPermissionTask 8, 3, 3, "com_sounds", sysCaptions_common_expression(70), "V" '"Hanganyagok"
    addThisPermissionTask 8, 4, 4, "com_newsounds_mam", sysCap_Perm_08_Commercials(4), "V" '"Hanganyagok hozzáadása MAM-ban"
    
    addThisPermissionTask 8, 5, 5, "com_sounds_export", sysCaptions_common_dialog(11), "V" '"Hanganyag exportálása"
    
    addThisPermissionTask 8, 6, 6, "com_database_details", sysCap_Perm_08_Commercials(6), "V" '"Törzs adatbázis"
    
    addThisPermissionTask 8, 10, 10, "com_dispo", sysCap_Perm_08_Commercials(10), "V" '"Reklám diszpó: egy nap szerkesztése"
    addThisPermissionTask 8, 11, 11, "com_dispo_interval", sysCap_Perm_08_Commercials(11), "V" '"Reklám diszpó: intervallumban"
    addThisPermissionTask 8, 12, 12, "com_dispo_interval_autodispo", sysCap_Perm_08_Commercials(12), "V" '"Reklám diszpó: auto dispó intervallumban"
    
    addThisPermissionTask 8, 20, 20, "com_templatesettings", sysCap_Perm_08_Commercials(20), "V" '"Sablon beállítások"
    addThisPermissionTask 8, 21, 21, "com_invoices", sysCap_Perm_08_Commercials(21), "V" '"Számlázás"
    
    addThisPermissionTask 8, 24, 24, "com_invoices_settings", sysCap_Perm_08_Commercials(24), "V" '"Számla beállítások"
    
    addThisPermissionTask 8, 31, 31, "com_framework", sysCap_Perm_08_Commercials(31), "V" '"Keretszerzõdések"
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_08_Commercials: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_09_News()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 9, 1, 1, "prg", "Program: News", "V"
    
    addThisPermissionTask 9, 2, 2, "nws_newslist", sysCap_Perm_09_News(2), "VOMND" '"Hírek lista"
    addThisPermissionTask 9, 4, 4, "nws_edit", sysCap_Perm_09_News(4), "VOMND" '"Hírek szerkesztése"
    addThisPermissionTask 9, 5, 5, "nws_blocks", sysCap_Perm_09_News(5), "VOMNDA" '"Hírblokkok szerkeszése"
    addThisPermissionTask 9, 7, 7, "nws_read", sysCap_Perm_09_News(7), "V" '"Hírek felolvasása"
    addThisPermissionTask 9, 8, 8, "nws_voicelist", sysCap_Perm_09_News(8), "VOMND" '"Voice lista"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_09_News: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_10_SimpleCLX()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 10, 1, 1, "prg", "Program: SimpleCLX", "V"
    ' clx
    addThisPermissionTask 10, 2, 2, "smp_blocks", sysCap_Perm_10_SimpleCLX(2), "V" '"CLX blokkok szerkesztése"
    addThisPermissionTask 10, 3, 3, "smp_blocks_export", sysCap_Perm_10_SimpleCLX(3), "V" '"CLX blokkok exportálása"
    addThisPermissionTask 10, 4, 4, "smp_blocks_export_settings", sysCap_Perm_10_SimpleCLX(4), "V" '"Export beállítások"
    addThisPermissionTask 10, 5, 5, "smp_blocks_wavsource", sysCap_Perm_10_SimpleCLX(5), "V" '"CLX blokkok DATA-WAV beállítása"
    
    ' import view
    addThisPermissionTask 10, 6, 6, "smp_import_clx", sysCap_Perm_10_SimpleCLX(6), "V" '"CLX és WAV import"
    addThisPermissionTask 10, 7, 7, "smp_import_clx_startstop", sysCap_Perm_10_SimpleCLX(7), "V" '"CLX import start/stop"
    addThisPermissionTask 10, 8, 8, "smp_import_wav_startstop", sysCap_Perm_10_SimpleCLX(8), "V" '"WAV import start/stop"
    addThisPermissionTask 10, 9, 9, "smp_import_settings", sysCap_Perm_10_SimpleCLX(9), "V" '"Import beállítások"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_10_SimpleCLX: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_11_Reporter()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 11, 1, 1, "prg", "Program: Reporter", "V"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_11_Reporter: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub addTasksToPermissions_12_MAM()
On Error GoTo ErrorHandler
    
    addThisPermissionTask 12, 1, 1, "prg", "Program: Media Asset Management", "V"
    
    addThisPermissionTask 12, 2, 2, "mam_flag_D", sysCap_Perm_11_12_MAM(2), "V" '"MAM: Dalok"
    addThisPermissionTask 12, 3, 3, "mam_flag_S", sysCap_Perm_11_12_MAM(3), "V" '"MAM: Szignálok"
    addThisPermissionTask 12, 4, 4, "mam_flag_C", sysCap_Perm_11_12_MAM(4), "V" '"MAM: CLX"
    addThisPermissionTask 12, 5, 5, "mam_flag_V", sysCap_Perm_11_12_MAM(5), "V" '"MAM: Voice"
    addThisPermissionTask 12, 6, 6, "mam_flag_R", sysCap_Perm_11_12_MAM(6), "V" '"MAM: Reklámok"
    
    ' songs
    addThisPermissionTask 12, 10, 10, "mam_00_D", sysCap_Perm_11_12_MAM(10), "V" '"Dalok: Alap adatok"
    addThisPermissionTask 12, 11, 11, "mam_01_D", sysCap_Perm_11_12_MAM(11), "V" '"Dalok: Tartalom"
    addThisPermissionTask 12, 12, 12, "mam_02_D", sysCap_Perm_11_12_MAM(12), "V" '"Dalok: MSM"
    addThisPermissionTask 12, 13, 13, "mam_03_D", sysCap_Perm_11_12_MAM(13), "V" '"Dalok: Gyártás"
    addThisPermissionTask 12, 14, 14, "mam_04_D", sysCap_Perm_11_12_MAM(14), "V" '"Dalok: Sugárzások"
    addThisPermissionTask 12, 15, 15, "mam_05_D", sysCap_Perm_11_12_MAM(15), "V" '"Dalok: Kapcsolat"
    addThisPermissionTask 12, 16, 16, "mam_06_D", sysCap_Perm_11_12_MAM(16), "V" '"Dalok: Megjegyzés"
    addThisPermissionTask 12, 17, 17, "mam_07_D", sysCap_Perm_11_12_MAM(17), "V" '"Dalok: Tulajdonságok"
    addThisPermissionTask 12, 18, 18, "mam_08_D", sysCap_Perm_11_12_MAM(18), "V"  '"Dalok: Kategóriák szerkesztése"
    addThisPermissionTask 12, 19, 19, "mam_09_D", sysCap_Perm_11_12_MAM(19), "V" ' '"Dalok: Cue pontok"
    addThisPermissionTask 12, 20, 20, "mam_10_D", sysCap_Perm_11_12_MAM(20), "V" '"Dalok: Trash kezelés"
    
    ' jingles
    addThisPermissionTask 12, 21, 21, "mam_00_S", sysCap_Perm_11_12_MAM(21), "V" '"Szignálok: Alap adatok", "V" '
    addThisPermissionTask 12, 22, 22, "mam_01_S", sysCap_Perm_11_12_MAM(22), "V" '"Szignálok: Tartalom", "V" '
    addThisPermissionTask 12, 23, 23, "mam_02_S", sysCap_Perm_11_12_MAM(23), "V" '"Szignálok: MSM", "V" '
    addThisPermissionTask 12, 24, 24, "mam_03_S", sysCap_Perm_11_12_MAM(24), "V" '"Szignálok: Gyártás", "V" '
    addThisPermissionTask 12, 25, 25, "mam_04_S", sysCap_Perm_11_12_MAM(25), "V" '"Szignálok: Sugárzások", "V" '
    addThisPermissionTask 12, 26, 26, "mam_05_S", sysCap_Perm_11_12_MAM(26), "V" '"Szignálok: Kapcsolat", "V" '
    addThisPermissionTask 12, 27, 27, "mam_06_S", sysCap_Perm_11_12_MAM(27), "V" '"Szignálok: Megjegyzés", "V" '
    addThisPermissionTask 12, 28, 28, "mam_07_S", sysCap_Perm_11_12_MAM(28), "V" '"Szignálok: Tulajdonságok", "V" '
    addThisPermissionTask 12, 29, 29, "mam_08_S", sysCap_Perm_11_12_MAM(29), "V" '"Szignálok: Kategóriák szerkesztése", "V" '
    addThisPermissionTask 12, 30, 30, "mam_09_S", sysCap_Perm_11_12_MAM(30), "V" '"Szignálok: Cue pontok", "V" '
    addThisPermissionTask 12, 31, 31, "mam_10_S", sysCap_Perm_11_12_MAM(31), "V" '"Szignálok: Trash kezelés", "V" '
    
    ' CLX '
    addThisPermissionTask 12, 32, 32, "mam_07_C", sysCap_Perm_11_12_MAM(32), "V" '"CLX: Alap adatok és tulajdonságok", "V" '
    addThisPermissionTask 12, 33, 33, "mam_08_C", sysCap_Perm_11_12_MAM(33), "V" '"CLX: Kategóriák szerkesztése", "V" '
    
    ' voice
    addThisPermissionTask 12, 40, 40, "mam_00_V", sysCap_Perm_11_12_MAM(40), "V" '"Voice: Alap adatok", "V" '
    addThisPermissionTask 12, 41, 41, "mam_01_V", sysCap_Perm_11_12_MAM(41), "V" '"Voice: Tartalom", "V" '
    addThisPermissionTask 12, 42, 42, "mam_02_V", sysCap_Perm_11_12_MAM(42), "V" '"Voice: MSM", "V" '
    addThisPermissionTask 12, 43, 43, "mam_03_V", sysCap_Perm_11_12_MAM(43), "V" '"Voice: Gyártás", "V" '
    addThisPermissionTask 12, 44, 44, "mam_04_V", sysCap_Perm_11_12_MAM(44), "V" '"Voice: Sugárzások", "V" '
    addThisPermissionTask 12, 45, 45, "mam_05_V", sysCap_Perm_11_12_MAM(45), "V" '"Voice: Kapcsolat", "V" '
    addThisPermissionTask 12, 46, 46, "mam_06_V", sysCap_Perm_11_12_MAM(46), "V" '"Voice: Megjegyzés", "V" '
    addThisPermissionTask 12, 47, 47, "mam_07_V", sysCap_Perm_11_12_MAM(47), "V" '"Voice: Tulajdonságok", "V" '
    addThisPermissionTask 12, 48, 48, "mam_08_V", sysCap_Perm_11_12_MAM(48), "V" '"Voice: Kategóriák szerkesztése", "V" '
    addThisPermissionTask 12, 49, 49, "mam_10_V", sysCap_Perm_11_12_MAM(49), "V" '"Voice: Trash kezelés", "V" '
    
    
    addThisPermissionTask 12, 50, 50, "mam_00_R", sysCap_Perm_11_12_MAM(50), "V" '"Reklámok: Alap adatok", "V" '
    addThisPermissionTask 12, 51, 51, "mam_01_R", sysCap_Perm_11_12_MAM(51), "V" '"Reklámok: Tartalom", "V" '
    addThisPermissionTask 12, 52, 52, "mam_02_R", sysCap_Perm_11_12_MAM(52), "V" '"Reklámok: MSM", "V" '
    addThisPermissionTask 12, 53, 53, "mam_03_R", sysCap_Perm_11_12_MAM(53), "V" '"Reklámok: Gyártás", "V" '
    addThisPermissionTask 12, 54, 54, "mam_04_R", sysCap_Perm_11_12_MAM(54), "V" '"Reklámok: Sugárzások", "V" '
    addThisPermissionTask 12, 55, 55, "mam_05_R", sysCap_Perm_11_12_MAM(55), "V" '"Reklámok: Kapcsolat", "V" '
    addThisPermissionTask 12, 56, 56, "mam_06_R", sysCap_Perm_11_12_MAM(56), "V" '"Reklámok: Megjegyzés", "V" '
    'addThisPermissionTask 12, 57, 57, "mam_07_R", "Reklámok: Tulajdonságok", "V" '
    'addThisPermissionTask 12, 58, 58, "mam_08_R", "Voice: Kategóriák szerkesztése", "V" '
    'addThisPermissionTask 12, 59, 59, "mam_10_R", "Voice: Trash kezelés", "V" '
     '
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings addTasksToPermissions_12_MAM: " & Err.Number & "  " & Err.Description)
End Sub
