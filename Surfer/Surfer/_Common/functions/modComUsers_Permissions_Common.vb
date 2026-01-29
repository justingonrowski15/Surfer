Option Strict Off
Option Explicit On

Imports vb = Microsoft.VisualBasic
'Imports Microsoft.VisualBasic.PowerPacks

Public Module modComUsers_Permissions_Common
    'this is used in application itself:

    Public appPermission_code() As String
    Public appPermission_type() As String
    Public appPermission_value() As String


    Public permission_ordr_01_AdminTools(20) As Short
    Public permission_code_01_AdminTools(20) As String
    Public permission_task_01_AdminTools(20) As String
    Public permission_type_01_AdminTools(20) As String

    Public permission_ordr_02_Player(20) As Short
    Public permission_code_02_Player(20) As String
    Public permission_task_02_Player(20) As String
    Public permission_type_02_Player(20) As String

    Public permission_ordr_03_PlaylistEditor(20) As Short
    Public permission_code_03_PlaylistEditor(20) As String
    Public permission_task_03_PlaylistEditor(20) As String
    Public permission_type_03_PlaylistEditor(20) As String

    Public permission_ordr_04_Surfer(20) As Short
    Public permission_code_04_Surfer(20) As String
    Public permission_task_04_Surfer(20) As String
    Public permission_type_04_Surfer(20) As String

    Public permission_ordr_05_StationCheck(20) As Short
    Public permission_code_05_StationCheck(20) As String
    Public permission_task_05_StationCheck(20) As String
    Public permission_type_05_StationCheck(20) As String

    Public permission_ordr_06_MusicScheduler(20) As Short
    Public permission_code_06_MusicScheduler(20) As String
    Public permission_task_06_MusicScheduler(20) As String
    Public permission_type_06_MusicScheduler(20) As String

    Public permission_ordr_07_NewMedia(20) As Short
    Public permission_code_07_NewMedia(20) As String
    Public permission_task_07_NewMedia(20) As String
    Public permission_type_07_NewMedia(20) As String

    Public permission_ordr_08_Commercials(40) As Short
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




    Public Sub addThisPermissionTask(ByRef appID As Short, ByRef order As Short, ByRef taskID As Short, ByRef taskCode As String, ByRef taskTitle As String, ByRef taskType As String)
        Try

            Select Case appID
                Case 1
                    If Len(permission_code_01_AdminTools(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use admintools: " & "ID: " & taskID & " code: " & permission_code_01_AdminTools(taskID))
                    End If

                    permission_ordr_01_AdminTools(taskID) = order
                    permission_code_01_AdminTools(taskID) = taskCode
                    permission_task_01_AdminTools(taskID) = taskTitle
                    permission_type_01_AdminTools(taskID) = taskType
                Case 2
                    If Len(permission_code_02_Player(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use player: " & "ID: " & taskID & " code: " & permission_code_02_Player(taskID))
                    End If

                    permission_ordr_02_Player(taskID) = order
                    permission_code_02_Player(taskID) = taskCode
                    permission_task_02_Player(taskID) = taskTitle
                    permission_type_02_Player(taskID) = taskType
                Case 3
                    If Len(permission_code_03_PlaylistEditor(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use playlisteditor: " & "ID: " & taskID & " code: " & permission_code_03_PlaylistEditor(taskID))
                    End If

                    permission_ordr_03_PlaylistEditor(taskID) = order
                    permission_code_03_PlaylistEditor(taskID) = taskCode
                    permission_task_03_PlaylistEditor(taskID) = taskTitle
                    permission_type_03_PlaylistEditor(taskID) = taskType
                Case 4
                    If Len(permission_code_04_Surfer(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use surfer: " & "ID: " & taskID & " code: " & permission_code_04_Surfer(taskID))
                    End If

                    permission_ordr_04_Surfer(taskID) = order
                    permission_code_04_Surfer(taskID) = taskCode
                    permission_task_04_Surfer(taskID) = taskTitle
                    permission_type_04_Surfer(taskID) = taskType
                Case 5
                    If Len(permission_code_05_StationCheck(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use stationcheck: " & "ID: " & taskID & " code: " & permission_code_05_StationCheck(taskID))
                    End If

                    permission_ordr_05_StationCheck(taskID) = order
                    permission_code_05_StationCheck(taskID) = taskCode
                    permission_task_05_StationCheck(taskID) = taskTitle
                    permission_type_05_StationCheck(taskID) = taskType
                Case 6
                    If Len(permission_code_06_MusicScheduler(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use musicscheduler: " & "ID: " & taskID & " code: " & permission_code_06_MusicScheduler(taskID))
                    End If

                    permission_ordr_06_MusicScheduler(taskID) = order
                    permission_code_06_MusicScheduler(taskID) = taskCode
                    permission_task_06_MusicScheduler(taskID) = taskTitle
                    permission_type_06_MusicScheduler(taskID) = taskType
                Case 7
                    If Len(permission_code_07_NewMedia(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use newmedia: " & "ID: " & taskID & " code: " & permission_code_07_NewMedia(taskID))
                    End If

                    permission_ordr_07_NewMedia(taskID) = order
                    permission_code_07_NewMedia(taskID) = taskCode
                    permission_task_07_NewMedia(taskID) = taskTitle
                    permission_type_07_NewMedia(taskID) = taskType
                Case 8
                    If Len(permission_code_08_Commercials(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use commercials: " & "ID: " & taskID & " code: " & permission_code_08_Commercials(taskID))
                    End If

                    permission_ordr_08_Commercials(taskID) = order
                    permission_code_08_Commercials(taskID) = taskCode
                    permission_task_08_Commercials(taskID) = taskTitle
                    permission_type_08_Commercials(taskID) = taskType
                Case 9
                    If Len(permission_code_09_News(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use news: " & "ID: " & taskID & " code: " & permission_code_09_News(taskID))
                    End If

                    permission_ordr_09_News(taskID) = CStr(order)
                    permission_code_09_News(taskID) = taskCode
                    permission_task_09_News(taskID) = taskTitle
                    permission_type_09_News(taskID) = taskType
                Case 10
                    If Len(permission_code_10_SimpleCLX(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use simpleclx: " & "ID: " & taskID & " code: " & permission_code_10_SimpleCLX(taskID))
                    End If

                    permission_ordr_10_SimpleCLX(taskID) = CStr(order)
                    permission_code_10_SimpleCLX(taskID) = taskCode
                    permission_task_10_SimpleCLX(taskID) = taskTitle
                    permission_type_10_SimpleCLX(taskID) = taskType

                Case 11
                    If Len(permission_code_11_Reporter(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use reporter: " & "ID: " & taskID & " code: " & permission_code_11_Reporter(taskID))
                    End If

                    permission_ordr_11_Reporter(taskID) = CStr(order)
                    permission_code_11_Reporter(taskID) = taskCode
                    permission_task_11_Reporter(taskID) = taskTitle
                    permission_type_11_Reporter(taskID) = taskType

                Case 12
                    If Len(permission_code_12_Mam(taskID)) > 0 Then
                        If Diagnostics.Debugger.IsAttached = True Then MsgBox("Already in use mam: " & "ID: " & taskID & " code: " & permission_code_12_Mam(taskID))
                    End If

                    permission_ordr_12_Mam(taskID) = CStr(order)
                    permission_code_12_Mam(taskID) = taskCode
                    permission_task_12_Mam(taskID) = taskTitle
                    permission_type_12_Mam(taskID) = taskType
            End Select
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addThisPermissionTask: " & ex.ToString)
        End Try

    End Sub

    Public Sub fillAppLogActionTypeArray()
        Try

            appLogActionTypeArray(1) = "login"
            appLogActionTypeArray(2) = "settings"
            appLogActionTypeArray(3) = "editing"
            appLogActionTypeArray(4) = "program"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "fillAppLogActionTypeArray: " & ex.ToString)
        End Try
    End Sub

    Public Sub fillAppLogActionEventArray()
        Try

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
            appLogActionEventArray(17) = "létező felülírása"
            appLogActionEventArray(18) = "tétel törlése"
            appLogActionEventArray(19) = "új tétel hozzáadása"
            appLogActionEventArray(20) = "sikertelen megnyitás"
            appLogActionEventArray(21) = "új létrehozása"
            appLogActionEventArray(22) = "külső selector fájl importálása"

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

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "fillAppLogActionEventArray: " & ex.ToString)
        End Try

    End Sub

    Public Sub addTasksToPermissions_01_AdminTools()
        Try
            'vis, ope, mod, new, del, air



            addThisPermissionTask(1, 1, 1, "prg", "Program: Admintools", "V")
            addThisPermissionTask(1, 2, 2, "adm_path", sysCap_Perm_01_AdminTools(2), "VM") '"Elérési utak szerkesztése"
            addThisPermissionTask(1, 3, 3, "adm_radiodata", sysCap_Perm_01_AdminTools(3), "VMND") '"Rádió adatainak szerkesztése"
            addThisPermissionTask(1, 4, 4, "adm_users", sysCap_Perm_01_AdminTools(4), "VOMND") '"Felhasználók adatainak szerkesztése"
            addThisPermissionTask(1, 5, 5, "adm_commercials", sysCap_Perm_01_AdminTools(5), "VMD") '"Commercials beállítások"
            addThisPermissionTask(1, 6, 6, "adm_news", sysCap_Perm_01_AdminTools(6), "VMND") '"News beállítások"
            addThisPermissionTask(1, 7, 7, "adm_player", sysCap_Perm_01_AdminTools(7), "VM") '"Player beállítások"
            addThisPermissionTask(1, 8, 8, "adm_reporter", sysCap_Perm_01_AdminTools(8), "VMD") '"Reporter beállítások"
            addThisPermissionTask(1, 9, 9, "adm_rds", sysCap_Perm_01_AdminTools(9), "VM") '"RDS beállítások"
            addThisPermissionTask(1, 10, 10, "adm_switchout", sysCap_Perm_01_AdminTools(10), "VM") '"SwitchOut beállítások"
            addThisPermissionTask(1, 11, 11, "adm_log", sysCap_Perm_01_AdminTools(11), "V") '"Naplók megtekintése"
            addThisPermissionTask(1, 12, 12, "adm_archiving", sysCap_Perm_01_AdminTools(12), "VMD") '"Szinkronizálási feladatok szerkesztése"
            addThisPermissionTask(1, 13, 13, "adm_syncprogram", sysCap_Perm_01_AdminTools(13), "VMD") '"Szinkronizáló program"
            addThisPermissionTask(1, 14, 14, "adm_version", sysCap_Perm_01_AdminTools(14), "V") '"Verziók megtekintése"
            addThisPermissionTask(1, 15, 15, "adm_mode", sysCap_Perm_01_AdminTools(15), "VM") '"Üzemmód beállítása"
            addThisPermissionTask(1, 16, 16, "adm_surfer", sysCap_Perm_01_AdminTools(16), "VM") '"Surfer beállítások"
            addThisPermissionTask(1, 17, 17, "adm_newmedia", sysCap_Perm_01_AdminTools(17), "VM") '"NewMedia beállítások"
            addThisPermissionTask(1, 18, 18, "adm_mam", sysCap_Perm_01_AdminTools(18), "VM") '"Media Asset Manager"
            addThisPermissionTask(1, 19, 19, "adm_voicerecorder", sysCap_Perm_01_AdminTools(19), "VM") '"Voice recoder beállítások"

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_01_AdminTools: " & ex.ToString)
        End Try

    End Sub

    Public Sub addTasksToPermissions_02_Player()
        Try

            addThisPermissionTask(2, 1, 1, "prg", "Program: Player", "V") '
            addThisPermissionTask(2, 2, 2, "ply_playlist", sysCaptions_common_expression(57), "VOMDA") '"Műsorlista"
            addThisPermissionTask(2, 3, 3, "ply_settings", sysCaptions_common_metadata(159), "VM") '"Beállítások"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_02_Player: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_03_PlaylistEditor()
        Try

            addThisPermissionTask(3, 1, 1, "prg", "Program: PlaylistEditor", "V") '
            addThisPermissionTask(3, 2, 2, "ped_playlist", sysCaptions_common_expression(57), "V") '"Műsorlista"
            addThisPermissionTask(3, 3, 3, "ped_templates", sysCaptions_common_expression(58), "V") '"Műsorsablonok"
            addThisPermissionTask(3, 4, 4, "ped_importexport", sysCaptions_common_expression(59), "V") '"Importálás"
            addThisPermissionTask(3, 5, 5, "ped_view", sysCaptions_common_expression(60), "V") '"Nézet"
            addThisPermissionTask(3, 6, 6, "ped_windows", sysCaptions_common_expression(61), "V") '"Ablakok"
            addThisPermissionTask(3, 7, 7, "ped_maintenance", sysCaptions_common_expression(62), "V") '"Karbantartás"
            addThisPermissionTask(3, 8, 8, "ped_log", sysCaptions_common_expression(63), "V") '"Naplók"
            'addThisPermissionTask 3, 8, 8, "ped_statistics", "Statisztikák", "V"

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_03_PlaylistEditor: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_04_Surfer()
        Try

            addThisPermissionTask(4, 1, 1, "prg", "Program: Surfer", "V") '
            addThisPermissionTask(4, 2, 2, "sur_browser", sysCap_Perm_04_Surfer(2), "V") '"SoundBrowser"
            addThisPermissionTask(4, 3, 3, "sur_browser-songs", sysCap_Perm_04_Surfer(3), "VOMNDA") '"SoundBrowser: Dalok"
            addThisPermissionTask(4, 4, 4, "sur_browser-jingles", sysCap_Perm_04_Surfer(4), "VOMNDA") '"SoundBrowser: Szignálok"
            addThisPermissionTask(4, 5, 5, "sur_browser-wav", sysCap_Perm_04_Surfer(5), "VOMNA") '"SoundBrowser: Wavok"
            addThisPermissionTask(4, 6, 6, "sur_browser-clx", sysCap_Perm_04_Surfer(6), "VOMNDA") '"SoundBrowser: CLX"
            addThisPermissionTask(4, 7, 7, "sur_browser-voice", sysCap_Perm_04_Surfer(7), "VOMNDA") '"SoundBrowser: Voice"

            addThisPermissionTask(4, 8, 8, "sur_fadeeditor", sysCaptions_common_expression(65), "V") '"Fade Editor"
            addThisPermissionTask(4, 9, 9, "sur_jinglepalette", sysCaptions_common_expression(66), "VOMNDA") '"Jingle paletta"
            addThisPermissionTask(4, 10, 10, "sur_voiceeditor", sysCaptions_common_expression(67), "VOMND") '"Voice editor"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_04_Surfer: " & ex.ToString)
        End Try
    End Sub


    Public Sub addTasksToPermissions_05_StationCheck()
        Try

            addThisPermissionTask(5, 1, 1, "prg", "Program: StationCheck", "V") '
            addThisPermissionTask(5, 2, 2, "sta_settings", sysCaptions_common_metadata(159), "V") '"Beállítások"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_05_StationCheck: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_06_MusicScheduler()
        Try

            addThisPermissionTask(6, 1, 1, "prg", "Program: MusicScheduler", "V") '
            addThisPermissionTask(6, 2, 2, "mus_settings", sysCaptions_common_expression(68), "VOMND") '"Zenei struktúrák"
            addThisPermissionTask(6, 3, 3, "mus_songs", sysCap_Perm_06_MusicScheduler(3), "VOMND") '"Kategorizálás: dalok"
            addThisPermissionTask(6, 4, 4, "mus_jingles", sysCap_Perm_06_MusicScheduler(4), "VOMND") '"Kategorizálás: szignálok"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_06_MusicScheduler: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_07_NewMedia()
        Try

            addThisPermissionTask(7, 1, 1, "prg", "Program: NewMedia", "V")
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_07_NewMedia: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_08_Commercials()
        Try

            addThisPermissionTask(8, 1, 1, "prg", "Program: Commercials", "V") '
            addThisPermissionTask(8, 2, 2, "com_orders", sysCaptions_common_expression(69), "V") '"Megrendelések"
            addThisPermissionTask(8, 3, 3, "com_sounds", sysCaptions_common_expression(70), "V") '"Hanganyagok"
            addThisPermissionTask(8, 4, 4, "com_newsounds_mam", sysCap_Perm_08_Commercials(4), "V") '"Hanganyagok hozzáadása MAM-ban"

            addThisPermissionTask(8, 5, 5, "com_sounds_export", sysCaptions_common_dialog(11), "V") '"Hanganyag exportálása"

            addThisPermissionTask(8, 6, 6, "com_database_details", sysCap_Perm_08_Commercials(6), "V") '"Törzs adatbázis"

            addThisPermissionTask(8, 10, 10, "com_dispo", sysCap_Perm_08_Commercials(10), "V") '"Reklám diszpó: egy nap szerkesztése"
            addThisPermissionTask(8, 11, 11, "com_dispo_interval", sysCap_Perm_08_Commercials(11), "V") '"Reklám diszpó: intervallumban"
            addThisPermissionTask(8, 12, 12, "com_dispo_interval_autodispo", sysCap_Perm_08_Commercials(12), "V") '"Reklám diszpó: auto dispó intervallumban"

            addThisPermissionTask(8, 20, 20, "com_templatesettings", sysCap_Perm_08_Commercials(20), "V") '"Sablon beállítások"
            addThisPermissionTask(8, 21, 21, "com_invoices", sysCap_Perm_08_Commercials(21), "V") '"Számlázás"

            addThisPermissionTask(8, 24, 24, "com_invoices_settings", sysCap_Perm_08_Commercials(24), "V") '"Számla beállítások"

            addThisPermissionTask(8, 31, 31, "com_framework", sysCap_Perm_08_Commercials(31), "V") '"Keretszerződések"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_08_Commercials: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_09_News()
        Try

            addThisPermissionTask(9, 1, 1, "prg", "Program: News", "V")

            addThisPermissionTask(9, 2, 2, "nws_newslist", sysCap_Perm_09_News(2), "VOMND") '"Hírek lista"
            addThisPermissionTask(9, 4, 4, "nws_edit", sysCap_Perm_09_News(4), "VOMND") '"Hírek szerkesztése"
            addThisPermissionTask(9, 5, 5, "nws_blocks", sysCap_Perm_09_News(5), "VOMNDA") '"Hírblokkok szerkeszése"
            addThisPermissionTask(9, 7, 7, "nws_read", sysCap_Perm_09_News(7), "V") '"Hírek felolvasása"
            addThisPermissionTask(9, 8, 8, "nws_voicelist", sysCap_Perm_09_News(8), "VOMND") '"Voice lista"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_09_News: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_10_SimpleCLX()
        Try

            addThisPermissionTask(10, 1, 1, "prg", "Program: SimpleCLX", "V")
            ' clx
            addThisPermissionTask(10, 2, 2, "smp_blocks", sysCap_Perm_10_SimpleCLX(2), "V") '"CLX blokkok szerkesztése"
            addThisPermissionTask(10, 3, 3, "smp_blocks_export", sysCap_Perm_10_SimpleCLX(3), "V") '"CLX blokkok exportálása"
            addThisPermissionTask(10, 4, 4, "smp_blocks_export_settings", sysCap_Perm_10_SimpleCLX(4), "V") '"Export beállítások"
            addThisPermissionTask(10, 5, 5, "smp_blocks_wavsource", sysCap_Perm_10_SimpleCLX(5), "V") '"CLX blokkok DATA-WAV beállítása"

            ' import view
            addThisPermissionTask(10, 6, 6, "smp_import_clx", sysCap_Perm_10_SimpleCLX(6), "V") '"CLX és WAV import"
            addThisPermissionTask(10, 7, 7, "smp_import_clx_startstop", sysCap_Perm_10_SimpleCLX(7), "V") '"CLX import start/stop"
            addThisPermissionTask(10, 8, 8, "smp_import_wav_startstop", sysCap_Perm_10_SimpleCLX(8), "V") '"WAV import start/stop"
            addThisPermissionTask(10, 9, 9, "smp_import_settings", sysCap_Perm_10_SimpleCLX(9), "V") '"Import beállítások"
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_10_SimpleCLX: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_11_Reporter()
        Try

            addThisPermissionTask(11, 1, 1, "prg", "Program: Reporter", "V")
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_11_Reporter: " & ex.ToString)
        End Try
    End Sub

    Public Sub addTasksToPermissions_12_MAM()
        Try

            addThisPermissionTask(12, 1, 1, "prg", "Program: Media Asset Management", "V")

            addThisPermissionTask(12, 2, 2, "mam_flag_D", sysCap_Perm_11_12_MAM(2), "V") '"MAM: Dalok"
            addThisPermissionTask(12, 3, 3, "mam_flag_S", sysCap_Perm_11_12_MAM(3), "V") '"MAM: Szignálok"
            addThisPermissionTask(12, 4, 4, "mam_flag_C", sysCap_Perm_11_12_MAM(4), "V") '"MAM: CLX"
            addThisPermissionTask(12, 5, 5, "mam_flag_V", sysCap_Perm_11_12_MAM(5), "V") '"MAM: Voice"
            addThisPermissionTask(12, 6, 6, "mam_flag_R", sysCap_Perm_11_12_MAM(6), "V") '"MAM: Reklámok"

            ' songs
            addThisPermissionTask(12, 10, 10, "mam_00_D", sysCap_Perm_11_12_MAM(10), "V") '"Dalok: Alap adatok"
            addThisPermissionTask(12, 11, 11, "mam_01_D", sysCap_Perm_11_12_MAM(11), "V") '"Dalok: Tartalom"
            addThisPermissionTask(12, 12, 12, "mam_02_D", sysCap_Perm_11_12_MAM(12), "V") '"Dalok: MSM"
            addThisPermissionTask(12, 13, 13, "mam_03_D", sysCap_Perm_11_12_MAM(13), "V") '"Dalok: Gyártás"
            addThisPermissionTask(12, 14, 14, "mam_04_D", sysCap_Perm_11_12_MAM(14), "V") '"Dalok: Sugárzások"
            addThisPermissionTask(12, 15, 15, "mam_05_D", sysCap_Perm_11_12_MAM(15), "V") '"Dalok: Kapcsolat"
            addThisPermissionTask(12, 16, 16, "mam_06_D", sysCap_Perm_11_12_MAM(16), "V") '"Dalok: Megjegyzés"
            addThisPermissionTask(12, 17, 17, "mam_07_D", sysCap_Perm_11_12_MAM(17), "V") '"Dalok: Tulajdonságok"
            addThisPermissionTask(12, 18, 18, "mam_08_D", sysCap_Perm_11_12_MAM(18), "V") '"Dalok: Kategóriák szerkesztése"
            addThisPermissionTask(12, 19, 19, "mam_09_D", sysCap_Perm_11_12_MAM(19), "V") ' '"Dalok: Cue pontok"
            addThisPermissionTask(12, 20, 20, "mam_10_D", sysCap_Perm_11_12_MAM(20), "V") '"Dalok: Trash kezelés"

            ' jingles
            addThisPermissionTask(12, 21, 21, "mam_00_S", sysCap_Perm_11_12_MAM(21), "V") '"Szignálok: Alap adatok", "V" '
            addThisPermissionTask(12, 22, 22, "mam_01_S", sysCap_Perm_11_12_MAM(22), "V") '"Szignálok: Tartalom", "V" '
            addThisPermissionTask(12, 23, 23, "mam_02_S", sysCap_Perm_11_12_MAM(23), "V") '"Szignálok: MSM", "V" '
            addThisPermissionTask(12, 24, 24, "mam_03_S", sysCap_Perm_11_12_MAM(24), "V") '"Szignálok: Gyártás", "V" '
            addThisPermissionTask(12, 25, 25, "mam_04_S", sysCap_Perm_11_12_MAM(25), "V") '"Szignálok: Sugárzások", "V" '
            addThisPermissionTask(12, 26, 26, "mam_05_S", sysCap_Perm_11_12_MAM(26), "V") '"Szignálok: Kapcsolat", "V" '
            addThisPermissionTask(12, 27, 27, "mam_06_S", sysCap_Perm_11_12_MAM(27), "V") '"Szignálok: Megjegyzés", "V" '
            addThisPermissionTask(12, 28, 28, "mam_07_S", sysCap_Perm_11_12_MAM(28), "V") '"Szignálok: Tulajdonságok", "V" '
            addThisPermissionTask(12, 29, 29, "mam_08_S", sysCap_Perm_11_12_MAM(29), "V") '"Szignálok: Kategóriák szerkesztése", "V" '
            addThisPermissionTask(12, 30, 30, "mam_09_S", sysCap_Perm_11_12_MAM(30), "V") '"Szignálok: Cue pontok", "V" '
            addThisPermissionTask(12, 31, 31, "mam_10_S", sysCap_Perm_11_12_MAM(31), "V") '"Szignálok: Trash kezelés", "V" '

            ' CLX '
            addThisPermissionTask(12, 32, 32, "mam_07_C", sysCap_Perm_11_12_MAM(32), "V") '"CLX: Alap adatok és tulajdonságok", "V" '
            addThisPermissionTask(12, 33, 33, "mam_08_C", sysCap_Perm_11_12_MAM(33), "V") '"CLX: Kategóriák szerkesztése", "V" '

            ' voice
            addThisPermissionTask(12, 40, 40, "mam_00_V", sysCap_Perm_11_12_MAM(40), "V") '"Voice: Alap adatok", "V" '
            addThisPermissionTask(12, 41, 41, "mam_01_V", sysCap_Perm_11_12_MAM(41), "V") '"Voice: Tartalom", "V" '
            addThisPermissionTask(12, 42, 42, "mam_02_V", sysCap_Perm_11_12_MAM(42), "V") '"Voice: MSM", "V" '
            addThisPermissionTask(12, 43, 43, "mam_03_V", sysCap_Perm_11_12_MAM(43), "V") '"Voice: Gyártás", "V" '
            addThisPermissionTask(12, 44, 44, "mam_04_V", sysCap_Perm_11_12_MAM(44), "V") '"Voice: Sugárzások", "V" '
            addThisPermissionTask(12, 45, 45, "mam_05_V", sysCap_Perm_11_12_MAM(45), "V") '"Voice: Kapcsolat", "V" '
            addThisPermissionTask(12, 46, 46, "mam_06_V", sysCap_Perm_11_12_MAM(46), "V") '"Voice: Megjegyzés", "V" '
            addThisPermissionTask(12, 47, 47, "mam_07_V", sysCap_Perm_11_12_MAM(47), "V") '"Voice: Tulajdonságok", "V" '
            addThisPermissionTask(12, 48, 48, "mam_08_V", sysCap_Perm_11_12_MAM(48), "V") '"Voice: Kategóriák szerkesztése", "V" '
            addThisPermissionTask(12, 49, 49, "mam_10_V", sysCap_Perm_11_12_MAM(49), "V") '"Voice: Trash kezelés", "V" '


            addThisPermissionTask(12, 50, 50, "mam_00_R", sysCap_Perm_11_12_MAM(50), "V") '"Reklámok: Alap adatok", "V" '
            addThisPermissionTask(12, 51, 51, "mam_01_R", sysCap_Perm_11_12_MAM(51), "V") '"Reklámok: Tartalom", "V" '
            addThisPermissionTask(12, 52, 52, "mam_02_R", sysCap_Perm_11_12_MAM(52), "V") '"Reklámok: MSM", "V" '
            addThisPermissionTask(12, 53, 53, "mam_03_R", sysCap_Perm_11_12_MAM(53), "V") '"Reklámok: Gyártás", "V" '
            addThisPermissionTask(12, 54, 54, "mam_04_R", sysCap_Perm_11_12_MAM(54), "V") '"Reklámok: Sugárzások", "V" '
            addThisPermissionTask(12, 55, 55, "mam_05_R", sysCap_Perm_11_12_MAM(55), "V") '"Reklámok: Kapcsolat", "V" '
            addThisPermissionTask(12, 56, 56, "mam_06_R", sysCap_Perm_11_12_MAM(56), "V") '"Reklámok: Megjegyzés", "V" '
            'addThisPermissionTask 12, 57, 57, "mam_07_R", "Reklámok: Tulajdonságok", "V" '
            'addThisPermissionTask 12, 58, 58, "mam_08_R", "Voice: Kategóriák szerkesztése", "V" '
            'addThisPermissionTask 12, 59, 59, "mam_10_R", "Voice: Trash kezelés", "V" '
            '
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "addTasksToPermissions_12_MAM: " & ex.ToString)
        End Try
    End Sub
End Module

Public Module modComUsers_Permissions_Extract
    Public tempPermissionCommandThisApp_All() As String
    Public permissionCommandThisApp() As String

    Public tempPermissionCommandMam_All() As String
    Public permissionCommandMAM() As String

    Public tempPermissionCommandDataAll_Radio() As String
    Public tempPermissionCommandDataAll_SongCategories() As String
    Public tempPermissionCommandDataAll_JingleGroups() As String
    Public tempPermissionCommandDataAll_CLXGroups() As String
    Public tempPermissionCommandDataAll_VoiceGroups() As String


    '********************************************************************************************
    '********************************************************************************************
    '*** DATA
    '********************************************************************************************
    '********************************************************************************************
    Public radioArray_VIS() As Boolean

    ' category: songs
    Public CAN_ADD_NEW_SONG As Boolean

    Public songCategoryArray_CAT_VIS() As Boolean
    Public songCategoryArray_CAT_MOD() As Boolean
    Public songCategoryArray_CAT_DEL() As Boolean
    Public QUERY_songCategory_CAT_VIS As String

    ' items: songs
    Public songCategoryArray_ITEM_VIS() As Boolean
    Public songCategoryArray_ITEM_MOD() As Boolean
    Public songCategoryArray_ITEM_NEW() As Boolean
    Public songCategoryArray_ITEM_DEL() As Boolean
    Public songCategoryArray_ITEM_AIR() As Boolean


    Public QUERY_songCategory_ITEM_VIS As String

    ' category: jingles
    Public CAN_ADD_NEW_JINGLE As Boolean

    Public jingleGroupArray_CAT_VIS() As Boolean
    Public jingleGroupArray_CAT_MOD() As Boolean
    Public jingleGroupArray_CAT_DEL() As Boolean
    Public QUERY_jingleGroup_CAT_VIS As String

    ' items: jingles
    Public jingleGroupArray_ITEM_VIS() As Boolean
    Public jingleGroupArray_ITEM_MOD() As Boolean
    Public jingleGroupArray_ITEM_NEW() As Boolean
    Public jingleGroupArray_ITEM_DEL() As Boolean
    Public jingleGroupArray_ITEM_AIR() As Boolean
    Public QUERY_jingleGroup_ITEM_VIS As String

    ' category: clx
    Public CAN_ADD_NEW_CLX As Boolean

    Public clxGroupArray_CAT_VIS() As Boolean
    Public clxGroupArray_CAT_MOD() As Boolean
    Public clxGroupArray_CAT_DEL() As Boolean
    Public QUERY_clxGroup_CAT_VIS As String

    ' items: clx
    Public clxGroupArray_ITEM_VIS() As Boolean
    Public clxGroupArray_ITEM_MOD() As Boolean
    Public clxGroupArray_ITEM_NEW() As Boolean
    Public clxGroupArray_ITEM_DEL() As Boolean
    Public clxGroupArray_ITEM_AIR() As Boolean
    Public QUERY_clxGroup_ITEM_VIS As String


    ' category: voice
    Public CAN_ADD_NEW_VOICE As Boolean

    Public voiceGroupArray_CAT_VIS() As Boolean
    Public voiceGroupArray_CAT_MOD() As Boolean
    Public voiceGroupArray_CAT_DEL() As Boolean
    Public QUERY_voiceGroup_CAT_VIS As String


    ' items: voice
    Public voiceGroupArray_ITEM_VIS() As Boolean
    Public voiceGroupArray_ITEM_MOD() As Boolean
    Public voiceGroupArray_ITEM_NEW() As Boolean
    Public voiceGroupArray_ITEM_DEL() As Boolean
    Public voiceGroupArray_ITEM_AIR() As Boolean
    Public QUERY_voiceGroup_ITEM_VIS As String

    Public CAN_ADD_NEW_AD As Boolean



    ' application permissions
    Public PERM_APP_01_adm_path As Boolean
    Public PERM_APP_01_adm_radiodata As Boolean
    Public PERM_APP_01_adm_users As Boolean
    Public PERM_APP_01_adm_commercials As Boolean
    Public PERM_APP_01_adm_news As Boolean
    Public PERM_APP_01_adm_player As Boolean
    Public PERM_APP_01_adm_reporter As Boolean
    Public PERM_APP_01_adm_voicerecorder As Boolean
    Public PERM_APP_01_adm_rds As Boolean
    Public PERM_APP_01_adm_switchout As Boolean
    Public PERM_APP_01_adm_log As Boolean
    Public PERM_APP_01_adm_archiving As Boolean
    Public PERM_APP_01_adm_syncprogram As Boolean
    Public PERM_APP_01_adm_version As Boolean
    Public PERM_APP_01_adm_mode As Boolean
    Public PERM_APP_01_adm_surfer As Boolean
    Public PERM_APP_01_adm_newmedia As Boolean
    Public PERM_APP_01_adm_simpleclx As Boolean

    Public PERM_APP_03_ped_playlist As Boolean
    Public PERM_APP_03_ped_templates As Boolean
    Public PERM_APP_03_ped_importexport As Boolean
    Public PERM_APP_03_ped_view As Boolean
    Public PERM_APP_03_ped_windows As Boolean
    Public PERM_APP_03_ped_maintenance As Boolean
    Public PERM_APP_03_ped_log As Boolean


    Public PERM_APP_04_sur_browser As Boolean
    Public PERM_APP_04_sur_browser_admin As Boolean
    Public PERM_APP_04_sur_fadeeditor As Boolean
    Public PERM_APP_04_sur_jinglepalette As Boolean
    Public PERM_APP_04_sur_voiceeditor As Boolean

    Public PERM_APP_06_mus_settings As Boolean
    Public PERM_APP_06_mus_songs As Boolean
    Public PERM_APP_06_mus_jingles As Boolean


    Public PERM_APP_08_com_orders As Boolean
    Public PERM_APP_08_com_sounds As Boolean
    Public PERM_APP_08_com_newsounds_mam As Boolean
    Public PERM_APP_08_com_sounds_export As Boolean
    Public PERM_APP_08_com_database_details As Boolean
    Public PERM_APP_08_com_dispo As Boolean
    Public PERM_APP_08_com_dispo_interval As Boolean
    Public PERM_APP_08_com_dispo_interval_autodispo As Boolean
    Public PERM_APP_08_com_templatesettings As Boolean
    Public PERM_APP_08_com_invoices As Boolean
    Public PERM_APP_08_com_invoices_settings As Boolean
    Public PERM_APP_08_com_framework As Boolean



    Public PERM_APP_09_nws_newslist As Boolean
    Public PERM_APP_09_nws_edit As Boolean
    Public PERM_APP_09_nws_blocks As Boolean
    Public PERM_APP_09_nws_read As Boolean
    Public PERM_APP_09_nws_voicelist As Boolean

    ' clx
    Public PERM_APP_10_smp_blocks As Boolean
    Public PERM_APP_10_smp_blocks_export As Boolean
    Public PERM_APP_10_smp_blocks_export_settings As Boolean
    Public PERM_APP_10_smp_blocks_wavsource As Boolean
    ' import view
    Public PERM_APP_10_smp_import_clx As Boolean
    Public PERM_APP_10_smp_import_clx_startstop As Boolean
    Public PERM_APP_10_smp_import_wav_startstop As Boolean
    Public PERM_APP_10_smp_import_settings As Boolean

    Public PERM_APP_12_prg As Boolean
    Public PERM_APP_12_mam_flag_D As Boolean
    Public PERM_APP_12_mam_flag_S As Boolean
    Public PERM_APP_12_mam_flag_C As Boolean
    Public PERM_APP_12_mam_flag_V As Boolean
    Public PERM_APP_12_mam_flag_R As Boolean ' added 20120608

    ' songs
    Public PERM_APP_12_mam_00_D As Boolean
    Public PERM_APP_12_mam_01_D As Boolean
    Public PERM_APP_12_mam_02_D As Boolean
    Public PERM_APP_12_mam_03_D As Boolean
    Public PERM_APP_12_mam_04_D As Boolean
    Public PERM_APP_12_mam_05_D As Boolean
    Public PERM_APP_12_mam_06_D As Boolean
    Public PERM_APP_12_mam_07_D As Boolean
    Public PERM_APP_12_mam_08_D As Boolean
    Public PERM_APP_12_mam_09_D As Boolean
    Public PERM_APP_12_mam_10_D As Boolean

    ' jingles
    Public PERM_APP_12_mam_00_S As Boolean
    Public PERM_APP_12_mam_01_S As Boolean
    Public PERM_APP_12_mam_02_S As Boolean
    Public PERM_APP_12_mam_03_S As Boolean
    Public PERM_APP_12_mam_04_S As Boolean
    Public PERM_APP_12_mam_05_S As Boolean
    Public PERM_APP_12_mam_06_S As Boolean
    Public PERM_APP_12_mam_07_S As Boolean
    Public PERM_APP_12_mam_08_S As Boolean
    Public PERM_APP_12_mam_09_S As Boolean
    Public PERM_APP_12_mam_10_S As Boolean

    ' CLX
    Public PERM_APP_12_mam_07_C As Boolean
    Public PERM_APP_12_mam_08_C As Boolean

    ' voice
    Public PERM_APP_12_mam_00_V As Boolean
    Public PERM_APP_12_mam_01_V As Boolean
    Public PERM_APP_12_mam_02_V As Boolean
    Public PERM_APP_12_mam_03_V As Boolean
    Public PERM_APP_12_mam_04_V As Boolean
    Public PERM_APP_12_mam_05_V As Boolean
    Public PERM_APP_12_mam_06_V As Boolean
    Public PERM_APP_12_mam_07_V As Boolean
    Public PERM_APP_12_mam_08_V As Boolean
    Public PERM_APP_12_mam_10_V As Boolean

    ' commericals ' added 20120608
    Public PERM_APP_12_mam_00_R As Boolean
    Public PERM_APP_12_mam_01_R As Boolean
    Public PERM_APP_12_mam_02_R As Boolean
    Public PERM_APP_12_mam_03_R As Boolean
    Public PERM_APP_12_mam_04_R As Boolean
    Public PERM_APP_12_mam_05_R As Boolean
    Public PERM_APP_12_mam_06_R As Boolean

    Public Sub setPermissionBooleanValues_01_AdminTools()

        Dim i As Short

        Try
            ' reset
            PERM_APP_01_adm_path = False
            PERM_APP_01_adm_radiodata = False
            PERM_APP_01_adm_users = False
            PERM_APP_01_adm_commercials = False
            PERM_APP_01_adm_news = False
            PERM_APP_01_adm_player = False
            PERM_APP_01_adm_reporter = False
            PERM_APP_01_adm_voicerecorder = False
            PERM_APP_01_adm_rds = False
            PERM_APP_01_adm_switchout = False
            PERM_APP_01_adm_log = False
            PERM_APP_01_adm_archiving = False
            PERM_APP_01_adm_syncprogram = False
            PERM_APP_01_adm_version = False
            PERM_APP_01_adm_mode = False
            PERM_APP_01_adm_surfer = False
            PERM_APP_01_adm_newmedia = False

            If adminUser = True Then
                PERM_APP_01_adm_path = True
                PERM_APP_01_adm_radiodata = True
                PERM_APP_01_adm_users = True
                PERM_APP_01_adm_commercials = True
                PERM_APP_01_adm_news = True
                PERM_APP_01_adm_player = True
                PERM_APP_01_adm_reporter = True
                PERM_APP_01_adm_voicerecorder = True
                PERM_APP_01_adm_rds = True
                PERM_APP_01_adm_switchout = True
                PERM_APP_01_adm_log = True
                PERM_APP_01_adm_archiving = True
                PERM_APP_01_adm_syncprogram = True
                PERM_APP_01_adm_version = True
                PERM_APP_01_adm_mode = True
                PERM_APP_01_adm_surfer = True
                PERM_APP_01_adm_newmedia = True

                Exit Sub
            End If

            If permissionCommandThisApp Is Nothing = True Then

            Else
                For i = 0 To UBound(permissionCommandThisApp)
                    If permissionCommandThisApp(i) = "adm_path" Then PERM_APP_01_adm_path = True
                    If permissionCommandThisApp(i) = "adm_radiodata" Then PERM_APP_01_adm_radiodata = True
                    If permissionCommandThisApp(i) = "adm_users" Then PERM_APP_01_adm_users = True
                    If permissionCommandThisApp(i) = "adm_commercials" Then PERM_APP_01_adm_commercials = True
                    If permissionCommandThisApp(i) = "adm_news" Then PERM_APP_01_adm_news = True
                    If permissionCommandThisApp(i) = "adm_player" Then PERM_APP_01_adm_player = True
                    If permissionCommandThisApp(i) = "adm_reporter" Then PERM_APP_01_adm_reporter = True
                    If permissionCommandThisApp(i) = "adm_voicerecorder" Then PERM_APP_01_adm_voicerecorder = True
                    If permissionCommandThisApp(i) = "adm_rds" Then PERM_APP_01_adm_rds = True
                    If permissionCommandThisApp(i) = "adm_switchout" Then PERM_APP_01_adm_switchout = True
                    If permissionCommandThisApp(i) = "adm_log" Then PERM_APP_01_adm_log = True
                    If permissionCommandThisApp(i) = "adm_archiving" Then PERM_APP_01_adm_archiving = True
                    If permissionCommandThisApp(i) = "adm_syncprogram" Then PERM_APP_01_adm_syncprogram = True
                    If permissionCommandThisApp(i) = "adm_version" Then PERM_APP_01_adm_version = True
                    If permissionCommandThisApp(i) = "adm_mode" Then PERM_APP_01_adm_mode = True
                    If permissionCommandThisApp(i) = "adm_surfer" Then PERM_APP_01_adm_surfer = True
                    If permissionCommandThisApp(i) = "adm_newmedia" Then PERM_APP_01_adm_newmedia = True

                Next i
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "setPermissionBooleanValues_01_AdminTools: " & ex.ToString)
        End Try
    End Sub

    Public Sub setPermissionBooleanValues_02_Player()
        Try

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "setPermissionBooleanValues_02_Player: " & ex.ToString)
        End Try
    End Sub

    '	Public Sub setPermissionBooleanValues_03_PlaylistEditor()
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		'reset
    '		PERM_APP_03_ped_playlist = False
    '		PERM_APP_03_ped_templates = False
    '		PERM_APP_03_ped_importexport = False
    '		PERM_APP_03_ped_view = False
    '		PERM_APP_03_ped_windows = False
    '		PERM_APP_03_ped_maintenance = False
    '		PERM_APP_03_ped_log = False

    '		If adminUser = True Then
    '			PERM_APP_03_ped_playlist = True
    '			PERM_APP_03_ped_templates = True
    '			PERM_APP_03_ped_importexport = True
    '			PERM_APP_03_ped_view = True
    '			PERM_APP_03_ped_windows = True
    '			PERM_APP_03_ped_maintenance = True
    '			PERM_APP_03_ped_log = True

    '			Exit Sub
    '		End If

    '        If permissionCommandThisApp Is Nothing = True Then

    '        Else
    '            For i = 0 To UBound(permissionCommandThisApp)
    '                If permissionCommandThisApp(i) = "ped_playlist" Then PERM_APP_03_ped_playlist = True
    '                If permissionCommandThisApp(i) = "ped_templates" Then PERM_APP_03_ped_templates = True
    '                If permissionCommandThisApp(i) = "ped_importexport" Then PERM_APP_03_ped_importexport = True
    '                If permissionCommandThisApp(i) = "ped_view" Then PERM_APP_03_ped_view = True
    '                If permissionCommandThisApp(i) = "ped_maintenance" Then PERM_APP_03_ped_maintenance = True
    '                If permissionCommandThisApp(i) = "ped_windows" Then PERM_APP_03_ped_windows = True
    '                If permissionCommandThisApp(i) = "ped_log" Then PERM_APP_03_ped_log = True
    '            Next i
    '        End If

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_03_PlaylistEditor: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub setPermissionBooleanValues_04_Surfer()
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		'reset
    '		PERM_APP_04_sur_browser = False
    '		PERM_APP_04_sur_browser_admin = False
    '		PERM_APP_04_sur_fadeeditor = False
    '		PERM_APP_04_sur_jinglepalette = False
    '		PERM_APP_04_sur_voiceeditor = False

    '		If adminUser = True Then
    '			PERM_APP_04_sur_browser = True
    '			PERM_APP_04_sur_browser_admin = True
    '			PERM_APP_04_sur_fadeeditor = True
    '			PERM_APP_04_sur_jinglepalette = True
    '			PERM_APP_04_sur_voiceeditor = True

    '			Exit Sub
    '		End If

    '        If permissionCommandThisApp Is Nothing = True Then

    '        Else
    '            For i = 0 To UBound(permissionCommandThisApp)
    '                If permissionCommandThisApp(i) = "sur_browser" Then PERM_APP_04_sur_browser = True
    '                If permissionCommandThisApp(i) = "sur_browser_admin" Then PERM_APP_04_sur_browser_admin = True
    '                If permissionCommandThisApp(i) = "sur_fadeeditor" Then PERM_APP_04_sur_fadeeditor = True
    '                If permissionCommandThisApp(i) = "sur_jinglepalette" Then PERM_APP_04_sur_jinglepalette = True
    '                If permissionCommandThisApp(i) = "sur_voiceeditor" Then PERM_APP_04_sur_voiceeditor = True
    '            Next i
    '        End If

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_04_Surfer: " & Err.Number & "  " & Err.Description)
    '	End Sub

    Public Sub setPermissionBooleanValues_06_MusicScheduler()

        Dim i As Short
        Try
            'reset
            PERM_APP_06_mus_settings = False
            PERM_APP_06_mus_songs = False
            PERM_APP_06_mus_jingles = False

            If adminUser = True Then
                PERM_APP_06_mus_settings = True
                PERM_APP_06_mus_songs = True
                PERM_APP_06_mus_jingles = True
                Exit Sub
            End If

            If permissionCommandThisApp Is Nothing = True Then

            Else
                For i = 0 To UBound(permissionCommandThisApp)
                    If permissionCommandThisApp(i) = "mus_settings" Then PERM_APP_06_mus_settings = True
                    If permissionCommandThisApp(i) = "mus_songs" Then PERM_APP_06_mus_songs = True
                    If permissionCommandThisApp(i) = "mus_jingles" Then PERM_APP_06_mus_jingles = True
                Next i
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "setPermissionBooleanValues_06_MusicScheduler: " & ex.ToString)
        End Try
    End Sub

    '	Public Sub setPermissionBooleanValues_08_Commercials()
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		'reset
    '		PERM_APP_08_com_orders = False
    '		PERM_APP_08_com_sounds = False
    '		PERM_APP_08_com_newsounds_mam = False
    '		PERM_APP_08_com_sounds_export = False
    '		PERM_APP_08_com_database_details = False
    '		PERM_APP_08_com_dispo = False
    '		PERM_APP_08_com_dispo_interval = False
    '		PERM_APP_08_com_dispo_interval_autodispo = False
    '		PERM_APP_08_com_templatesettings = False
    '		PERM_APP_08_com_invoices = False
    '		PERM_APP_08_com_invoices_settings = False
    '		PERM_APP_08_com_framework = False

    '		If adminUser = True Then
    '			PERM_APP_08_com_orders = True
    '			PERM_APP_08_com_sounds = True
    '			PERM_APP_08_com_newsounds_mam = True
    '			PERM_APP_08_com_sounds_export = True
    '			PERM_APP_08_com_database_details = True
    '			PERM_APP_08_com_dispo = True
    '			PERM_APP_08_com_dispo_interval = True
    '			PERM_APP_08_com_dispo_interval_autodispo = True
    '			PERM_APP_08_com_templatesettings = True
    '			PERM_APP_08_com_invoices = True
    '			PERM_APP_08_com_invoices_settings = True
    '			PERM_APP_08_com_framework = True
    '			Exit Sub
    '		End If

    '        If permissionCommandThisApp Is Nothing = True Then

    '        Else
    '            For i = 0 To UBound(permissionCommandThisApp)
    '                If permissionCommandThisApp(i) = "com_orders" Then PERM_APP_08_com_orders = True
    '                If permissionCommandThisApp(i) = "com_sounds" Then PERM_APP_08_com_sounds = True
    '                If permissionCommandThisApp(i) = "com_newsounds_mam" Then PERM_APP_08_com_newsounds_mam = True
    '                If permissionCommandThisApp(i) = "com_sounds_export" Then PERM_APP_08_com_sounds_export = True
    '                If permissionCommandThisApp(i) = "com_database_details" Then PERM_APP_08_com_database_details = True
    '                If permissionCommandThisApp(i) = "com_dispo" Then PERM_APP_08_com_dispo = True
    '                If permissionCommandThisApp(i) = "com_dispo_interval" Then PERM_APP_08_com_dispo_interval = True
    '                If permissionCommandThisApp(i) = "com_dispo_interval_autodispo" Then PERM_APP_08_com_dispo_interval_autodispo = True
    '                If permissionCommandThisApp(i) = "com_templatesettings" Then PERM_APP_08_com_templatesettings = True
    '                If permissionCommandThisApp(i) = "com_invoices" Then PERM_APP_08_com_invoices = True
    '                If permissionCommandThisApp(i) = "com_invoices_settings" Then PERM_APP_08_com_invoices_settings = True
    '                If permissionCommandThisApp(i) = "com_framework" Then PERM_APP_08_com_framework = True
    '            Next i
    '        End If

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_08_Commercials: " & Err.Number & "  " & Err.Description)
    '	End Sub

    Public Sub setPermissionBooleanValues_09_News()

        Dim i As Short

        Try
            'reset
            PERM_APP_09_nws_newslist = False
            PERM_APP_09_nws_edit = False
            PERM_APP_09_nws_blocks = False
            PERM_APP_09_nws_read = False
            PERM_APP_09_nws_voicelist = False

            If adminUser = True Then
                PERM_APP_09_nws_newslist = True
                PERM_APP_09_nws_edit = True
                PERM_APP_09_nws_blocks = True
                PERM_APP_09_nws_read = True
                PERM_APP_09_nws_voicelist = True

                Exit Sub
            End If

            If permissionCommandThisApp Is Nothing = True Then

            Else
                For i = 0 To UBound(permissionCommandThisApp)
                    If permissionCommandThisApp(i) = "nws_newslist" Then PERM_APP_09_nws_newslist = True
                    If permissionCommandThisApp(i) = "nws_edit" Then PERM_APP_09_nws_edit = True
                    If permissionCommandThisApp(i) = "nws_blocks" Then PERM_APP_09_nws_blocks = True
                    If permissionCommandThisApp(i) = "nws_read" Then PERM_APP_09_nws_read = True
                    If permissionCommandThisApp(i) = "nws_voicelist" Then PERM_APP_09_nws_voicelist = True
                Next i
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setPermissionBooleanValues_09_News: " & ex.ToString)
        End Try

    End Sub

    Public Sub setPermissionBooleanValues_10_SimpleCLX()

        Dim i As Short

        Try
            ' reset
            PERM_APP_10_smp_blocks = False
            PERM_APP_10_smp_blocks_export = False
            PERM_APP_10_smp_blocks_export_settings = False
            PERM_APP_10_smp_blocks_wavsource = False

            PERM_APP_10_smp_import_clx = False
            PERM_APP_10_smp_import_clx_startstop = False
            PERM_APP_10_smp_import_wav_startstop = False
            PERM_APP_10_smp_import_settings = False

            If adminUser = True Or defIsAutoStarted = True Then
                PERM_APP_10_smp_blocks = True
                PERM_APP_10_smp_blocks_export = True
                PERM_APP_10_smp_blocks_export_settings = True
                PERM_APP_10_smp_blocks_wavsource = True

                PERM_APP_10_smp_import_clx = True
                PERM_APP_10_smp_import_clx_startstop = True
                PERM_APP_10_smp_import_wav_startstop = True
                PERM_APP_10_smp_import_settings = True
                Exit Sub
            End If

            If permissionCommandThisApp Is Nothing = True Then

            Else
                For i = 0 To UBound(permissionCommandThisApp)
                    If permissionCommandThisApp(i) = "smp_blocks" Then PERM_APP_10_smp_blocks = True
                    If permissionCommandThisApp(i) = "smp_blocks_export" Then PERM_APP_10_smp_blocks_export = True
                    If permissionCommandThisApp(i) = "smp_blocks_export_settings" Then PERM_APP_10_smp_blocks_export_settings = True
                    If permissionCommandThisApp(i) = "smp_blocks_wavsource" Then PERM_APP_10_smp_blocks_wavsource = True

                    If permissionCommandThisApp(i) = "smp_import_clx" Then PERM_APP_10_smp_import_clx = True
                    If permissionCommandThisApp(i) = "smp_import_clx_startstop" Then PERM_APP_10_smp_import_clx_startstop = True
                    If permissionCommandThisApp(i) = "smp_import_wav_startstop" Then PERM_APP_10_smp_import_wav_startstop = True
                    If permissionCommandThisApp(i) = "smp_import_settings" Then PERM_APP_10_smp_import_settings = True
                Next i
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setPermissionBooleanValues_10_SimpleCLX: " & ex.ToString)
        End Try
    End Sub

    Public Sub setPermissionBooleanValues_12_MAM()

        Dim i As Short

        Try
            ' first reset permissions if updated
            PERM_APP_12_prg = False
            PERM_APP_12_mam_flag_D = False
            PERM_APP_12_mam_flag_S = False
            PERM_APP_12_mam_flag_C = False
            PERM_APP_12_mam_flag_V = False
            PERM_APP_12_mam_flag_R = False

            PERM_APP_12_mam_00_D = False
            PERM_APP_12_mam_01_D = False
            PERM_APP_12_mam_02_D = False
            PERM_APP_12_mam_03_D = False
            PERM_APP_12_mam_04_D = False
            PERM_APP_12_mam_05_D = False
            PERM_APP_12_mam_06_D = False
            PERM_APP_12_mam_07_D = False
            PERM_APP_12_mam_08_D = False
            PERM_APP_12_mam_09_D = False
            PERM_APP_12_mam_10_D = False

            ' jingles
            PERM_APP_12_mam_00_S = False
            PERM_APP_12_mam_01_S = False
            PERM_APP_12_mam_02_S = False
            PERM_APP_12_mam_03_S = False
            PERM_APP_12_mam_04_S = False
            PERM_APP_12_mam_05_S = False
            PERM_APP_12_mam_06_S = False
            PERM_APP_12_mam_07_S = False
            PERM_APP_12_mam_08_S = False
            PERM_APP_12_mam_09_S = False
            PERM_APP_12_mam_10_S = False

            ' CLX
            PERM_APP_12_mam_07_C = False
            PERM_APP_12_mam_08_C = False

            ' voice
            PERM_APP_12_mam_00_V = False
            PERM_APP_12_mam_01_V = False
            PERM_APP_12_mam_02_V = False
            PERM_APP_12_mam_03_V = False
            PERM_APP_12_mam_04_V = False
            PERM_APP_12_mam_05_V = False
            PERM_APP_12_mam_06_V = False
            PERM_APP_12_mam_07_V = False
            PERM_APP_12_mam_08_V = False
            PERM_APP_12_mam_10_V = False

            ' commercials
            PERM_APP_12_mam_00_R = False
            PERM_APP_12_mam_01_R = False
            PERM_APP_12_mam_02_R = False
            PERM_APP_12_mam_03_R = False
            PERM_APP_12_mam_04_R = False
            PERM_APP_12_mam_05_R = False
            PERM_APP_12_mam_06_R = False

            If adminUser = True Then
                PERM_APP_12_prg = True
                PERM_APP_12_mam_flag_D = True
                PERM_APP_12_mam_flag_S = True
                PERM_APP_12_mam_flag_C = True
                PERM_APP_12_mam_flag_V = True
                PERM_APP_12_mam_flag_R = True

                CAN_ADD_NEW_AD = True

                PERM_APP_12_mam_00_D = True
                PERM_APP_12_mam_01_D = True
                PERM_APP_12_mam_02_D = True
                PERM_APP_12_mam_03_D = True
                PERM_APP_12_mam_04_D = True
                PERM_APP_12_mam_05_D = True
                PERM_APP_12_mam_06_D = True
                PERM_APP_12_mam_07_D = True
                PERM_APP_12_mam_08_D = True
                PERM_APP_12_mam_09_D = True
                PERM_APP_12_mam_10_D = True

                ' jingles
                PERM_APP_12_mam_00_S = True
                PERM_APP_12_mam_01_S = True
                PERM_APP_12_mam_02_S = True
                PERM_APP_12_mam_03_S = True
                PERM_APP_12_mam_04_S = True
                PERM_APP_12_mam_05_S = True
                PERM_APP_12_mam_06_S = True
                PERM_APP_12_mam_07_S = True
                PERM_APP_12_mam_08_S = True
                PERM_APP_12_mam_09_S = True
                PERM_APP_12_mam_10_S = True

                ' CLX
                PERM_APP_12_mam_07_C = True
                PERM_APP_12_mam_08_C = True

                ' voice
                PERM_APP_12_mam_00_V = True
                PERM_APP_12_mam_01_V = True
                PERM_APP_12_mam_02_V = True
                PERM_APP_12_mam_03_V = True
                PERM_APP_12_mam_04_V = True
                PERM_APP_12_mam_05_V = True
                PERM_APP_12_mam_06_V = True
                PERM_APP_12_mam_07_V = True
                PERM_APP_12_mam_08_V = True
                PERM_APP_12_mam_10_V = True

                PERM_APP_12_mam_00_R = True
                PERM_APP_12_mam_01_R = True
                PERM_APP_12_mam_02_R = True
                PERM_APP_12_mam_03_R = True
                PERM_APP_12_mam_04_R = True
                PERM_APP_12_mam_05_R = True
                PERM_APP_12_mam_06_R = True

                Exit Sub
            End If

            If permissionCommandMAM Is Nothing = True Then

            Else
                For i = 0 To UBound(permissionCommandMAM)
                    If permissionCommandMAM(i) = "prg" Then PERM_APP_12_prg = True
                    If permissionCommandMAM(i) = "mam_flag_D" Then PERM_APP_12_mam_flag_D = True
                    If permissionCommandMAM(i) = "mam_flag_S" Then PERM_APP_12_mam_flag_S = True
                    If permissionCommandMAM(i) = "mam_flag_C" Then PERM_APP_12_mam_flag_C = True
                    If permissionCommandMAM(i) = "mam_flag_V" Then PERM_APP_12_mam_flag_V = True
                    If permissionCommandMAM(i) = "mam_flag_R" Then
                        PERM_APP_12_mam_flag_R = True
                        CAN_ADD_NEW_AD = True
                    End If

                    If permissionCommandMAM(i) = "mam_00_D" Then PERM_APP_12_mam_00_D = True
                    If permissionCommandMAM(i) = "mam_01_D" Then PERM_APP_12_mam_01_D = True
                    If permissionCommandMAM(i) = "mam_02_D" Then PERM_APP_12_mam_02_D = True
                    If permissionCommandMAM(i) = "mam_03_D" Then PERM_APP_12_mam_03_D = True
                    If permissionCommandMAM(i) = "mam_04_D" Then PERM_APP_12_mam_04_D = True
                    If permissionCommandMAM(i) = "mam_05_D" Then PERM_APP_12_mam_05_D = True
                    If permissionCommandMAM(i) = "mam_06_D" Then PERM_APP_12_mam_06_D = True
                    If permissionCommandMAM(i) = "mam_07_D" Then PERM_APP_12_mam_07_D = True
                    If permissionCommandMAM(i) = "mam_08_D" Then PERM_APP_12_mam_08_D = True
                    If permissionCommandMAM(i) = "mam_09_D" Then PERM_APP_12_mam_09_D = True
                    If permissionCommandMAM(i) = "mam_10_D" Then PERM_APP_12_mam_10_D = True

                    ' jingles
                    If permissionCommandMAM(i) = "mam_00_S" Then PERM_APP_12_mam_00_S = True
                    If permissionCommandMAM(i) = "mam_01_S" Then PERM_APP_12_mam_01_S = True
                    If permissionCommandMAM(i) = "mam_02_S" Then PERM_APP_12_mam_02_S = True
                    If permissionCommandMAM(i) = "mam_03_S" Then PERM_APP_12_mam_03_S = True
                    If permissionCommandMAM(i) = "mam_04_S" Then PERM_APP_12_mam_04_S = True
                    If permissionCommandMAM(i) = "mam_05_S" Then PERM_APP_12_mam_05_S = True
                    If permissionCommandMAM(i) = "mam_06_S" Then PERM_APP_12_mam_06_S = True
                    If permissionCommandMAM(i) = "mam_07_S" Then PERM_APP_12_mam_07_S = True
                    If permissionCommandMAM(i) = "mam_08_S" Then PERM_APP_12_mam_08_S = True
                    If permissionCommandMAM(i) = "mam_09_S" Then PERM_APP_12_mam_09_S = True
                    If permissionCommandMAM(i) = "mam_10_S" Then PERM_APP_12_mam_10_S = True

                    ' CLX
                    If permissionCommandMAM(i) = "mam_07_C" Then PERM_APP_12_mam_07_C = True
                    If permissionCommandMAM(i) = "mam_08_C" Then PERM_APP_12_mam_08_C = True

                    ' voice
                    If permissionCommandMAM(i) = "mam_00_V" Then PERM_APP_12_mam_00_V = True
                    If permissionCommandMAM(i) = "mam_01_V" Then PERM_APP_12_mam_01_V = True
                    If permissionCommandMAM(i) = "mam_02_V" Then PERM_APP_12_mam_02_V = True
                    If permissionCommandMAM(i) = "mam_03_V" Then PERM_APP_12_mam_03_V = True
                    If permissionCommandMAM(i) = "mam_04_V" Then PERM_APP_12_mam_04_V = True
                    If permissionCommandMAM(i) = "mam_05_V" Then PERM_APP_12_mam_05_V = True
                    If permissionCommandMAM(i) = "mam_06_V" Then PERM_APP_12_mam_06_V = True
                    If permissionCommandMAM(i) = "mam_07_V" Then PERM_APP_12_mam_07_V = True
                    If permissionCommandMAM(i) = "mam_08_V" Then PERM_APP_12_mam_08_V = True
                    If permissionCommandMAM(i) = "mam_10_V" Then PERM_APP_12_mam_10_V = True

                    ' commarcials
                    If permissionCommandMAM(i) = "mam_00_R" Then PERM_APP_12_mam_00_R = True
                    If permissionCommandMAM(i) = "mam_01_R" Then PERM_APP_12_mam_01_R = True
                    If permissionCommandMAM(i) = "mam_02_R" Then PERM_APP_12_mam_02_R = True
                    If permissionCommandMAM(i) = "mam_03_R" Then PERM_APP_12_mam_03_R = True
                    If permissionCommandMAM(i) = "mam_04_R" Then PERM_APP_12_mam_04_R = True
                    If permissionCommandMAM(i) = "mam_05_R" Then PERM_APP_12_mam_05_R = True
                    If permissionCommandMAM(i) = "mam_06_R" Then PERM_APP_12_mam_06_R = True

                Next i
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "setPermissionBooleanValues_12_MAM: " & ex.ToString)
        End Try
    End Sub

    '********************************************************************************************
    '********************************************************************************************
    '*** COMMON
    '********************************************************************************************
    '********************************************************************************************
    Public Sub openThisUserPermissionThisApp(ByRef selApp As Short)

        Dim rs As ADODB.Recordset
        Dim query As String
        Dim userGroupsCommand As String

        Dim lngStartTime As Integer

        Try
            lngStartTime = GetTickCount

            ' check frm42netdatabase.conSQLStructures 'defStructureDatabase
            If checkSQLDatabase("structure") = False Then
                rs = Nothing
                Exit Sub
            End If

            'MsgBox("openThisUserPermissionThisApp: " & selApp)

            rs = New ADODB.Recordset
            rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient
            query = "SELECT " & defUserUserGroupCommand & " FROM " & defUserTable & " WHERE " & defUserTableID & " = " & currentUserID
            rs.Open(query, conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

            If rs.RecordCount > 0 Then
                userGroupsCommand = "" & rs.Fields(defUserUserGroupCommand).Value
                ' first put all app commands in array: tempPermissionCommandThisApp
                extractUserGroupThisApp(selApp, userGroupsCommand)
            End If

            rs.Close()
            rs = Nothing

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "openThisUserPermissionThisApp: " & ex.ToString)
            CloseConnection("structure", False)
        End Try
    End Sub

    Private Sub extractUserGroupThisApp(ByRef selApp As Short, ByRef selCommand As String)

        Dim userGroupCommandArray() As String
        Dim i As Short
        Dim thisUserGroupID As Integer

        Dim rs As ADODB.Recordset
        Dim field_thisApp As String
        Dim field_Mam As String
        Dim field_Data_Radio As String
        Dim field_Data_SongCategories As String
        Dim field_Data_JingleGroup As String
        Dim field_Data_ClxGroup As String
        Dim field_Data_VoiceGroup As String

        Dim query As String

        Dim thisAppCommand As String
        Dim thisMamCommand As String

        Dim thisDataCommand_Radio As String
        Dim thisDataCommand_SongCategories As String
        Dim thisDataCommand_JingleGroups As String
        Dim thisDataCommand_ClxGroups As String
        Dim thisDataCommand_VoiceGroups As String
        Dim lastIndex As Short

        'Static prevThisDataCommand_SongCategories As String

        Try
            ' check frm42netdatabase.conSQLStructures 'defStructureDatabase
            If checkSQLDatabase("structure") = False Then
                'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
                rs = Nothing
                Exit Sub
            End If

            'defPermissionSource 1=usergroups, 2=user own
            'defPermissionSourceID = ID of group or user own

            rs = New ADODB.Recordset
            rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient

            field_thisApp = "pApp" & Format(selApp, "00")
            field_Mam = "pApp12"
            field_Data_Radio = "pRad"
            field_Data_SongCategories = "pDat01"
            field_Data_JingleGroup = "pDat02"
            field_Data_ClxGroup = "pDat03"
            field_Data_VoiceGroup = "pDat04"

            query = "SELECT " & defPermissionSource & ", " & defPermissionSourceID & ", " & field_thisApp & ", " & field_Mam & ", " & field_Data_Radio & ", " & field_Data_SongCategories & ", " & field_Data_JingleGroup & ", " & field_Data_ClxGroup & ", " & field_Data_VoiceGroup & " " & "FROM " & defTblPermissions
            rs.Open(query, conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)


            userGroupCommandArray = Split(selCommand, "|")

            Erase tempPermissionCommandThisApp_All
            Erase tempPermissionCommandMam_All
            Erase tempPermissionCommandDataAll_Radio
            Erase tempPermissionCommandDataAll_SongCategories
            Erase tempPermissionCommandDataAll_JingleGroups
            Erase tempPermissionCommandDataAll_CLXGroups
            Erase tempPermissionCommandDataAll_VoiceGroups

            'MsgBox("extractUserGroupThisApp")

            If userGroupCommandArray Is Nothing = True Then
                ' do nothing
            Else
                For i = 0 To UBound(userGroupCommandArray)
                    thisUserGroupID = checkLongNumeric(userGroupCommandArray(i))

                    If thisUserGroupID = 1 Then adminUser = True

                    If thisUserGroupID > 0 Then
                        rs.MoveFirst()
                        rs.Find(defPermissionSourceID & " = " & thisUserGroupID)

                        If rs.AbsolutePosition > 0 Then
                            ' application
                            thisAppCommand = XORDecryption("usergroup", "" & rs.Fields(field_thisApp).Value)
                            ReDim Preserve tempPermissionCommandThisApp_All(lastIndex)
                            tempPermissionCommandThisApp_All(lastIndex) = thisAppCommand

                            ' mam
                            thisMamCommand = XORDecryption("usergroup", "" & rs.Fields(field_Mam).Value)
                            ReDim Preserve tempPermissionCommandMam_All(lastIndex)
                            tempPermissionCommandMam_All(lastIndex) = thisMamCommand

                            ' database: radio
                            thisDataCommand_Radio = XORDecryption("usergroup", "" & rs.Fields(field_Data_Radio).Value)
                            ReDim Preserve tempPermissionCommandDataAll_Radio(lastIndex)
                            tempPermissionCommandDataAll_Radio(lastIndex) = thisDataCommand_Radio

                            ' database: songs
                            thisDataCommand_SongCategories = XORDecryption("usergroup", "" & rs.Fields(field_Data_SongCategories).Value)
                            ReDim Preserve tempPermissionCommandDataAll_SongCategories(lastIndex)
                            tempPermissionCommandDataAll_SongCategories(lastIndex) = thisDataCommand_SongCategories

                            'prevThisDataCommand_SongCategories = thisDataCommand_SongCategories

                            ' database: jingles
                            thisDataCommand_JingleGroups = XORDecryption("usergroup", "" & rs.Fields(field_Data_JingleGroup).Value)
                            ReDim Preserve tempPermissionCommandDataAll_JingleGroups(lastIndex)
                            tempPermissionCommandDataAll_JingleGroups(lastIndex) = thisDataCommand_JingleGroups

                            ' database: clx
                            thisDataCommand_ClxGroups = XORDecryption("usergroup", "" & rs.Fields(field_Data_ClxGroup).Value)
                            ReDim Preserve tempPermissionCommandDataAll_CLXGroups(lastIndex)
                            tempPermissionCommandDataAll_CLXGroups(lastIndex) = thisDataCommand_ClxGroups

                            ' database: voices
                            thisDataCommand_VoiceGroups = XORDecryption("usergroup", "" & rs.Fields(field_Data_VoiceGroup).Value)
                            ReDim Preserve tempPermissionCommandDataAll_VoiceGroups(lastIndex)
                            tempPermissionCommandDataAll_VoiceGroups(lastIndex) = thisDataCommand_VoiceGroups

                            lastIndex = lastIndex + 1
                        End If
                    End If
                Next i
            End If

            rs.Close()
            'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
            rs = Nothing

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "extractUserGroupThisApp: " & ex.ToString)
            CloseConnection("structure", False)
        End Try
    End Sub

    '*********************************************************************************
    '*********************************************************************************
    '*** application
    '*********************************************************************************
    '*********************************************************************************
    Public Sub createBiggestPermissionArrayForThisAppication(ByRef selArray_Code() As String)

        Dim i As Short
        Dim thisTaskCode As String

        Dim j As Short
        Dim f As Short
        Dim G As Short

        Dim selTaskCommand As String
        Dim foundTaskCommand As String

        Dim tmpArray_Code() As String

        Dim this_VIS As String

        Dim lastIndex As Short

        Try
            tmpArray_Code = selArray_Code 'Microsoft.VisualBasic.Compatibility.VB6.CopyArray(selArray_Code)

            Erase permissionCommandThisApp

            If tempPermissionCommandThisApp_All Is Nothing = True Then Exit Sub

            For i = LBound(tmpArray_Code) To UBound(tmpArray_Code)
                thisTaskCode = getAvailableElementString(tmpArray_Code, CInt(i), "createBiggestPermissionArrayForThisAppication")
                If Len(thisTaskCode) > 0 Then
                    this_VIS = "vix"

                    'search for thisTaskCode
                    For j = 0 To UBound(tempPermissionCommandThisApp_All)
                        selTaskCommand = tempPermissionCommandThisApp_All(j)
                        If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                        foundTaskCommand = ""
                        f = InStr(1, selTaskCommand, thisTaskCode & "~")
                        If f > 0 Then
                            foundTaskCommand = Mid(selTaskCommand, f)
                            G = InStr(1, foundTaskCommand, "|")
                            foundTaskCommand = Left(foundTaskCommand, G - 1)
                            If InStr(1, foundTaskCommand, "vis") > 0 Then this_VIS = "vis"
                        End If
                    Next j

                    ' result:
                    If this_VIS = "vis" Then
                        ReDim Preserve permissionCommandThisApp(lastIndex)
                        permissionCommandThisApp(lastIndex) = thisTaskCode

                        lastIndex = lastIndex + 1
                    End If
                End If
            Next i
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForThisAppication: " & ex.ToString)
        End Try
    End Sub

    Public Sub createBiggestPermissionArrayForMAM()

        Dim i As Short
        Dim thisTaskCode As String

        Dim j As Short
        Dim f As Short
        Dim G As Short

        Dim selTaskCommand As String
        Dim foundTaskCommand As String

        Dim tmpArray_Code() As String

        Dim this_VIS As String

        Dim lastIndex As Short

        Try
            tmpArray_Code = permission_code_12_Mam 'Microsoft.VisualBasic.Compatibility.VB6.CopyArray(permission_code_12_Mam)

            Erase permissionCommandMAM

            If tempPermissionCommandMam_All Is Nothing = True Then Exit Sub

            For i = LBound(tmpArray_Code) To UBound(tmpArray_Code)
                thisTaskCode = getAvailableElementString(tmpArray_Code, CInt(i))
                If Len(thisTaskCode) > 0 Then
                    this_VIS = "vix"

                    'search for thisTaskCode
                    For j = 0 To UBound(tempPermissionCommandMam_All)
                        selTaskCommand = tempPermissionCommandMam_All(j)
                        If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                        foundTaskCommand = ""
                        f = InStr(1, selTaskCommand, thisTaskCode & "~")
                        If f > 0 Then
                            foundTaskCommand = Mid(selTaskCommand, f)
                            G = InStr(1, foundTaskCommand, "|")
                            foundTaskCommand = Left(foundTaskCommand, G - 1)
                            If InStr(1, foundTaskCommand, "vis") > 0 Then this_VIS = "vis"
                        End If
                    Next j

                    ' result:
                    If this_VIS = "vis" Then
                        ReDim Preserve permissionCommandMAM(lastIndex)
                        permissionCommandMAM(lastIndex) = thisTaskCode

                        lastIndex = lastIndex + 1
                    End If
                End If
            Next i

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForMAM: " & ex.ToString)
        End Try
    End Sub

    Public Sub createBiggestPermissionArrayForDatabase_Radio()

        Try

            Dim G As Integer
            Dim thisGroupTitle As String
            Dim thisTaskCode As String

            Dim selTaskCommand As String
            Dim foundTaskCommand As String


            Dim j As Short

            Dim S As Short ' start
            Dim E As Short ' end

            ' discover, does all radios have right
            Dim existingRadios As Short

            Dim commonCategoriesFound As Boolean

            'MsgBox("createBiggestPermissionArrayForDatabase_Radio")

            If adminUser = True Then
                ReDim Preserve radioArray_VIS(UBound(radioArray))

                For G = LBound(radioArray) To UBound(radioArray)
                    thisGroupTitle = getAvailableElementString(radioArray, G)
                    If Len(Trim(thisGroupTitle)) > 0 Then
                        radioArray_VIS(G) = True
                    End If
                Next G

                radioArray_VIS(0) = True

                'WriteLog "radio: " & UBound(radioArray) & " " & UBound(radioArray_VIS)
                'WriteLog "height/width" & defNonClientHeight & " " & defNonClinetWidth

                'MsgBox("adminUser = True")

                Exit Sub
            End If

            'MsgBox(UBound(tempPermissionCommandDataAll_Radio))

            If radioArray Is Nothing = True Or tempPermissionCommandDataAll_Radio Is Nothing = True Then
                Debug.Print("radioArray is Nothing Or tempPermissionCommandDataAll_Radio Is Nothing")
            Else

                ' reset
                Erase radioArray_VIS
                ReDim Preserve radioArray_VIS(UBound(radioArray))
                radioArray_VIS(0) = False

                For G = 0 To UBound(radioArray)
                    thisGroupTitle = getAvailableElementString(radioArray, G)
                    ' existing group
                    If Len(Trim(thisGroupTitle)) > 0 Then

                        existingRadios = existingRadios + 1
                        ' search for group ID in permission command
                        thisTaskCode = "ID_" & G
                        For j = 0 To UBound(tempPermissionCommandDataAll_Radio)
                            selTaskCommand = tempPermissionCommandDataAll_Radio(j)
                            If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                            foundTaskCommand = ""
                            S = InStr(1, selTaskCommand, thisTaskCode & "~")
                            If S > 0 Then
                                foundTaskCommand = Mid(selTaskCommand, S)
                                E = InStr(1, foundTaskCommand, "|")
                                foundTaskCommand = Left(foundTaskCommand, E - 1)

                                ' category
                                If InStr(1, foundTaskCommand, "vis") > 0 Then radioArray_VIS(G) = True
                            End If

                            If InStr(1, selTaskCommand, "100~ID_0~V~vis") > 0 Then commonCategoriesFound = True
                        Next j
                    End If
                Next G


                ' detect if 'Kozos kategoriak' found
                If existingRadios > 0 And commonCategoriesFound = True Then
                    radioArray_VIS(0) = True
                End If

                'MsgBox("adminUser = False")
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForDatabase_Radio: " & ex.ToString)
        End Try
    End Sub

    '	Public Function foundFirstEnabledRadio() As Integer
    '		On Error GoTo ErrorHandler

    '		Dim r As Integer
    '		Dim thisRadio As String

    '		For r = LBound(radioArray) To UBound(radioArray)
    '			thisRadio = getAvailableElementString(radioArray, r)
    '			If Len(thisRadio) > 0 Then
    '				If radioArray_VIS(r) = True Then
    '					foundFirstEnabledRadio = r
    '					Exit Function
    '				End If
    '			End If
    '		Next r

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("SETTINGS - ERR", "foundFirstEnabledRadio: " & Err.Number & "  " & Err.Description & "  " & Erl())
    '	End Function

    Public Sub createBiggestPermissionArrayForDatabase_Songs()

        Try


            Dim G As Integer
            Dim thisGroupTitle As String
            Dim thisTaskCode As String

            Dim selTaskCommand As String
            Dim foundTaskCommand As String

            Dim j As Short

            Dim S As Short ' start
            Dim E As Short ' end

            Dim canSearch As Boolean

            Dim uboundValueOfCategory As Integer ' prevent error if empty table

            ' reset
            CAN_ADD_NEW_SONG = False

            Erase songCategoryArray_CAT_VIS
            Erase songCategoryArray_CAT_MOD
            Erase songCategoryArray_CAT_DEL

            Erase songCategoryArray_ITEM_VIS
            Erase songCategoryArray_ITEM_MOD
            Erase songCategoryArray_ITEM_NEW
            Erase songCategoryArray_ITEM_DEL
            Erase songCategoryArray_ITEM_AIR


            ' database: clx groups
            QUERY_songCategory_CAT_VIS = ""
            QUERY_songCategory_ITEM_VIS = ""

            If adminUser = True Then
                If songCategoryArray Is Nothing = True Then
                    uboundValueOfCategory = 0
                Else
                    uboundValueOfCategory = UBound(songCategoryArray)
                End If

                ReDim Preserve songCategoryArray_CAT_VIS(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_CAT_MOD(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_CAT_DEL(UBound(songCategoryArray))

                ReDim Preserve songCategoryArray_ITEM_VIS(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_MOD(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_NEW(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_DEL(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_AIR(UBound(songCategoryArray))

                ' enable non categorized and items from deleted category
                songCategoryArray_CAT_VIS(0) = True
                songCategoryArray_CAT_MOD(0) = True
                songCategoryArray_CAT_DEL(0) = True

                songCategoryArray_ITEM_VIS(0) = True
                songCategoryArray_ITEM_MOD(0) = True
                songCategoryArray_ITEM_NEW(0) = True

                songCategoryArray_ITEM_DEL(0) = True
                songCategoryArray_ITEM_AIR(0) = True

                If songCategoryArray Is Nothing = True Then

                Else

                    For G = LBound(songCategoryArray) To UBound(songCategoryArray)
                        thisGroupTitle = getAvailableElementString(songCategoryArray, G)
                        'Debug.Print("createBiggestPermissionArrayForDatabase_Songs " & thisGroupTitle)

                        If Len(Trim(thisGroupTitle)) > 0 Then
                            songCategoryArray_CAT_VIS(G) = True
                            songCategoryArray_CAT_MOD(G) = True
                            songCategoryArray_CAT_DEL(G) = True

                            songCategoryArray_ITEM_VIS(G) = True
                            songCategoryArray_ITEM_MOD(G) = True
                            songCategoryArray_ITEM_NEW(G) = True

                            songCategoryArray_ITEM_DEL(G) = True
                            songCategoryArray_ITEM_AIR(G) = True
                        End If
                    Next G
                End If

                CAN_ADD_NEW_SONG = True

                Exit Sub
            End If


            If songCategoryArray Is Nothing = True Or tempPermissionCommandDataAll_SongCategories Is Nothing = True Then

            Else
                ReDim Preserve songCategoryArray_CAT_VIS(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_CAT_MOD(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_CAT_DEL(UBound(songCategoryArray))

                ReDim Preserve songCategoryArray_ITEM_VIS(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_MOD(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_NEW(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_DEL(UBound(songCategoryArray))
                ReDim Preserve songCategoryArray_ITEM_AIR(UBound(songCategoryArray))

                For G = 0 To UBound(songCategoryArray)
                    thisGroupTitle = getAvailableElementString(songCategoryArray, G)
                    ' 0th or existing group
                    If G = 0 Or Len(Trim(thisGroupTitle)) > 0 Then
                        ' search for group ID in permission command
                        If G > 0 Then
                            thisTaskCode = "ID_" & G
                        Else
                            thisTaskCode = "ID_-1" ' non categorized or songs of deleted category
                        End If

                        For j = 0 To UBound(tempPermissionCommandDataAll_SongCategories)
                            selTaskCommand = tempPermissionCommandDataAll_SongCategories(j)
                            If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                            foundTaskCommand = ""
                            S = InStr(1, selTaskCommand, thisTaskCode & "~")
                            If S > 0 Then
                                foundTaskCommand = Mid(selTaskCommand, S)
                                E = InStr(1, foundTaskCommand, "|")
                                foundTaskCommand = Left(foundTaskCommand, E - 1)
                                canSearch = False

                                If G <> 0 Then
                                    If radioArray_VIS(songCategoryRadioIDArray(G)) = True Then canSearch = True
                                Else
                                    If G = 0 Then canSearch = True
                                End If

                                If canSearch = True Then
                                    ' category
                                    If InStr(1, foundTaskCommand, "cvis") > 0 Then songCategoryArray_CAT_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "cmod") > 0 Then songCategoryArray_CAT_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "cdel") > 0 Then songCategoryArray_CAT_DEL(G) = True

                                    ' items
                                    If InStr(1, foundTaskCommand, "ivis") > 0 Then songCategoryArray_ITEM_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "imod") > 0 Then songCategoryArray_ITEM_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "inew") > 0 Then
                                        songCategoryArray_ITEM_NEW(G) = True
                                        CAN_ADD_NEW_SONG = True
                                    End If
                                    If InStr(1, foundTaskCommand, "idel") > 0 Then songCategoryArray_ITEM_DEL(G) = True
                                    If InStr(1, foundTaskCommand, "iair") > 0 Then songCategoryArray_ITEM_AIR(G) = True
                                End If
                            End If
                        Next j

                        If songCategoryArray_CAT_VIS(G) = False Then QUERY_songCategory_CAT_VIS = QUERY_songCategory_CAT_VIS & "" & G & ", "
                        If songCategoryArray_ITEM_VIS(G) = False Then QUERY_songCategory_ITEM_VIS = QUERY_songCategory_ITEM_VIS & "" & G & ", "
                    End If
                Next G

                ' visibility: category
                QUERY_songCategory_CAT_VIS = Trim(QUERY_songCategory_CAT_VIS)
                If Right(QUERY_songCategory_CAT_VIS, 1) = "," Then QUERY_songCategory_CAT_VIS = Left(QUERY_songCategory_CAT_VIS, Len(QUERY_songCategory_CAT_VIS) - 1)

                ' visibility: items in category
                QUERY_songCategory_ITEM_VIS = Trim(QUERY_songCategory_ITEM_VIS)
                If Right(QUERY_songCategory_ITEM_VIS, 1) = "," Then QUERY_songCategory_ITEM_VIS = Left(QUERY_songCategory_ITEM_VIS, Len(QUERY_songCategory_ITEM_VIS) - 1)
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForDatabase_Songs: " & ex.ToString)
        End Try
    End Sub

    Public Sub createBiggestPermissionArrayForDatabase_Jingles()

        Dim G As Integer
        Dim thisGroupTitle As String
        Dim thisTaskCode As String

        Dim selTaskCommand As String
        Dim foundTaskCommand As String


        Dim j As Short

        Dim S As Short ' start
        Dim E As Short ' end

        Dim canSearch As Boolean

        Dim uboundValueOfCategory As Integer ' prevent error if empty table

        Try
            ' reset
            CAN_ADD_NEW_JINGLE = False

            Erase jingleGroupArray_CAT_VIS
            Erase jingleGroupArray_CAT_MOD
            Erase jingleGroupArray_CAT_DEL

            Erase jingleGroupArray_ITEM_VIS
            Erase jingleGroupArray_ITEM_MOD
            Erase jingleGroupArray_ITEM_NEW

            Erase jingleGroupArray_ITEM_DEL
            Erase jingleGroupArray_ITEM_AIR


            QUERY_jingleGroup_CAT_VIS = ""
            QUERY_jingleGroup_ITEM_VIS = ""

            ' database: Jingle groups

            If adminUser = True Then
                If jingleGroupArray Is Nothing = True Then
                    uboundValueOfCategory = 0
                Else
                    uboundValueOfCategory = UBound(jingleGroupArray)
                End If


                ReDim Preserve jingleGroupArray_CAT_VIS(uboundValueOfCategory)
                ReDim Preserve jingleGroupArray_CAT_MOD(uboundValueOfCategory)
                ReDim Preserve jingleGroupArray_CAT_DEL(uboundValueOfCategory)

                ReDim Preserve jingleGroupArray_ITEM_VIS(uboundValueOfCategory)
                ReDim Preserve jingleGroupArray_ITEM_MOD(uboundValueOfCategory)
                ReDim Preserve jingleGroupArray_ITEM_NEW(uboundValueOfCategory)
                ReDim Preserve jingleGroupArray_ITEM_DEL(uboundValueOfCategory)
                ReDim Preserve jingleGroupArray_ITEM_AIR(uboundValueOfCategory)

                jingleGroupArray_CAT_VIS(0) = True
                jingleGroupArray_CAT_MOD(0) = True
                jingleGroupArray_CAT_DEL(0) = True

                jingleGroupArray_ITEM_VIS(0) = True
                jingleGroupArray_ITEM_MOD(0) = True
                jingleGroupArray_ITEM_NEW(0) = True

                jingleGroupArray_ITEM_DEL(0) = True
                jingleGroupArray_ITEM_AIR(0) = True

                If jingleGroupArray Is Nothing = True Then

                Else
                    For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
                        thisGroupTitle = getAvailableElementString(jingleGroupArray, G)

                        If Len(Trim(thisGroupTitle)) > 0 Then
                            jingleGroupArray_CAT_VIS(G) = True
                            jingleGroupArray_CAT_MOD(G) = True
                            jingleGroupArray_CAT_DEL(G) = True

                            jingleGroupArray_ITEM_VIS(G) = True
                            jingleGroupArray_ITEM_MOD(G) = True
                            jingleGroupArray_ITEM_NEW(G) = True
                            jingleGroupArray_ITEM_DEL(G) = True
                            jingleGroupArray_ITEM_AIR(G) = True
                        End If
                    Next G
                End If

                CAN_ADD_NEW_JINGLE = True
                Exit Sub
            End If

            If jingleGroupArray Is Nothing = True Or tempPermissionCommandDataAll_JingleGroups Is Nothing = True Then

            Else
                ReDim Preserve jingleGroupArray_CAT_VIS(UBound(jingleGroupArray))
                ReDim Preserve jingleGroupArray_CAT_MOD(UBound(jingleGroupArray))
                ReDim Preserve jingleGroupArray_CAT_DEL(UBound(jingleGroupArray))

                ReDim Preserve jingleGroupArray_ITEM_VIS(UBound(jingleGroupArray))
                ReDim Preserve jingleGroupArray_ITEM_MOD(UBound(jingleGroupArray))
                ReDim Preserve jingleGroupArray_ITEM_NEW(UBound(jingleGroupArray))
                ReDim Preserve jingleGroupArray_ITEM_DEL(UBound(jingleGroupArray))
                ReDim Preserve jingleGroupArray_ITEM_AIR(UBound(jingleGroupArray))

                For G = 0 To UBound(jingleGroupArray)
                    thisGroupTitle = getAvailableElementString(jingleGroupArray, G)
                    ' existing group
                    If G = 0 Or Len(Trim(thisGroupTitle)) > 0 Then
                        ' search for group ID in permission command
                        If G > 0 Then
                            thisTaskCode = "ID_" & G
                        Else
                            thisTaskCode = "ID_-1" ' non categorized or songs of deleted category
                        End If
                        For j = 0 To UBound(tempPermissionCommandDataAll_JingleGroups)
                            selTaskCommand = tempPermissionCommandDataAll_JingleGroups(j)
                            If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                            foundTaskCommand = ""
                            S = InStr(1, selTaskCommand, thisTaskCode & "~")
                            If S > 0 Then
                                foundTaskCommand = Mid(selTaskCommand, S)
                                E = InStr(1, foundTaskCommand, "|")
                                foundTaskCommand = Left(foundTaskCommand, E - 1)
                                canSearch = False

                                If G <> 0 Then
                                    If radioArray_VIS(jingleGroupRadioIDArray(G)) = True Then canSearch = True
                                Else
                                    If G = 0 Then canSearch = True
                                End If

                                If canSearch = True Then
                                    ' category
                                    If InStr(1, foundTaskCommand, "cvis") > 0 Then jingleGroupArray_CAT_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "cmod") > 0 Then jingleGroupArray_CAT_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "cdel") > 0 Then jingleGroupArray_CAT_DEL(G) = True

                                    ' items
                                    If InStr(1, foundTaskCommand, "ivis") > 0 Then jingleGroupArray_ITEM_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "imod") > 0 Then jingleGroupArray_ITEM_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "inew") > 0 Then
                                        jingleGroupArray_ITEM_NEW(G) = True
                                        CAN_ADD_NEW_JINGLE = True
                                    End If
                                    If InStr(1, foundTaskCommand, "idel") > 0 Then jingleGroupArray_ITEM_DEL(G) = True
                                    If InStr(1, foundTaskCommand, "iair") > 0 Then jingleGroupArray_ITEM_AIR(G) = True
                                End If
                            End If
                        Next j

                        If jingleGroupArray_CAT_VIS(G) = False Then QUERY_jingleGroup_CAT_VIS = QUERY_jingleGroup_CAT_VIS & "" & G & ", "
                        If jingleGroupArray_ITEM_VIS(G) = False Then QUERY_jingleGroup_ITEM_VIS = QUERY_jingleGroup_ITEM_VIS & "" & G & ", "
                    End If
                Next G

                ' visibility: category
                QUERY_jingleGroup_CAT_VIS = Trim(QUERY_jingleGroup_CAT_VIS)
                If Right(QUERY_jingleGroup_CAT_VIS, 1) = "," Then QUERY_jingleGroup_CAT_VIS = Left(QUERY_jingleGroup_CAT_VIS, Len(QUERY_jingleGroup_CAT_VIS) - 1)

                ' visibility: items in category
                QUERY_jingleGroup_ITEM_VIS = Trim(QUERY_jingleGroup_ITEM_VIS)
                If Right(QUERY_jingleGroup_ITEM_VIS, 1) = "," Then QUERY_jingleGroup_ITEM_VIS = Left(QUERY_jingleGroup_ITEM_VIS, Len(QUERY_jingleGroup_ITEM_VIS) - 1)
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForDatabase_Jingles: " & ex.ToString)
        End Try
    End Sub

    Public Sub createBiggestPermissionArrayForDatabase_CLX()

        Dim G As Integer
        Dim thisGroupTitle As String
        Dim thisTaskCode As String

        Dim selTaskCommand As String
        Dim foundTaskCommand As String


        Dim j As Short

        Dim S As Short ' start
        Dim E As Short ' end

        Dim canSearch As Boolean

        Dim uboundValueOfCategory As Integer ' prevent error if empty table

        ' reset
        CAN_ADD_NEW_CLX = False

        Try
            Erase clxGroupArray_CAT_VIS
            Erase clxGroupArray_CAT_MOD
            Erase clxGroupArray_CAT_DEL

            Erase clxGroupArray_ITEM_VIS
            Erase clxGroupArray_ITEM_MOD
            Erase clxGroupArray_ITEM_NEW

            Erase clxGroupArray_ITEM_DEL
            Erase clxGroupArray_ITEM_AIR

            QUERY_clxGroup_CAT_VIS = ""
            QUERY_clxGroup_ITEM_VIS = ""

            ' database: clx groups

            If adminUser = True Then
                If clxGroupArray Is Nothing = True Then
                    uboundValueOfCategory = 0
                Else
                    uboundValueOfCategory = UBound(clxGroupArray)
                End If

                ReDim Preserve clxGroupArray_CAT_VIS(uboundValueOfCategory)
                ReDim Preserve clxGroupArray_CAT_MOD(uboundValueOfCategory)
                ReDim Preserve clxGroupArray_CAT_DEL(uboundValueOfCategory)

                ReDim Preserve clxGroupArray_ITEM_VIS(uboundValueOfCategory)
                ReDim Preserve clxGroupArray_ITEM_MOD(uboundValueOfCategory)
                ReDim Preserve clxGroupArray_ITEM_NEW(uboundValueOfCategory)
                ReDim Preserve clxGroupArray_ITEM_DEL(uboundValueOfCategory)
                ReDim Preserve clxGroupArray_ITEM_AIR(uboundValueOfCategory)

                ' enable non categorized and items from deleted category
                clxGroupArray_CAT_VIS(0) = True
                clxGroupArray_CAT_MOD(0) = True
                clxGroupArray_CAT_DEL(0) = True

                clxGroupArray_ITEM_VIS(0) = True
                clxGroupArray_ITEM_MOD(0) = True
                clxGroupArray_ITEM_NEW(0) = True

                clxGroupArray_ITEM_DEL(0) = True
                clxGroupArray_ITEM_AIR(0) = True

                If clxGroupArray Is Nothing = True Then

                Else
                    For G = LBound(clxGroupArray) To UBound(clxGroupArray)
                        thisGroupTitle = getAvailableElementString(clxGroupArray, G)

                        If Len(Trim(thisGroupTitle)) > 0 Then
                            clxGroupArray_CAT_VIS(G) = True
                            clxGroupArray_CAT_MOD(G) = True
                            clxGroupArray_CAT_DEL(G) = True

                            clxGroupArray_ITEM_VIS(G) = True
                            clxGroupArray_ITEM_MOD(G) = True
                            clxGroupArray_ITEM_NEW(G) = True
                            clxGroupArray_ITEM_DEL(G) = True
                            clxGroupArray_ITEM_AIR(G) = True
                        End If
                    Next G
                End If

                CAN_ADD_NEW_CLX = True
                Exit Sub
            End If

            If clxGroupArray Is Nothing = True Or tempPermissionCommandDataAll_CLXGroups Is Nothing = True Then

            Else
                ReDim Preserve clxGroupArray_CAT_VIS(UBound(clxGroupArray))
                ReDim Preserve clxGroupArray_CAT_MOD(UBound(clxGroupArray))
                ReDim Preserve clxGroupArray_CAT_DEL(UBound(clxGroupArray))

                ReDim Preserve clxGroupArray_ITEM_VIS(UBound(clxGroupArray))
                ReDim Preserve clxGroupArray_ITEM_MOD(UBound(clxGroupArray))
                ReDim Preserve clxGroupArray_ITEM_NEW(UBound(clxGroupArray))
                ReDim Preserve clxGroupArray_ITEM_DEL(UBound(clxGroupArray))
                ReDim Preserve clxGroupArray_ITEM_AIR(UBound(clxGroupArray))

                For G = 0 To UBound(clxGroupArray)
                    thisGroupTitle = getAvailableElementString(clxGroupArray, G)
                    ' existing group
                    If G = 0 Or Len(Trim(thisGroupTitle)) > 0 Then
                        ' search for group ID in permission command
                        If G > 0 Then
                            thisTaskCode = "ID_" & G
                        Else
                            thisTaskCode = "ID_-1" ' non categorized or songs of deleted category
                        End If

                        For j = 0 To UBound(tempPermissionCommandDataAll_CLXGroups)
                            selTaskCommand = tempPermissionCommandDataAll_CLXGroups(j)
                            If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                            foundTaskCommand = ""
                            S = InStr(1, selTaskCommand, thisTaskCode & "~")
                            If S > 0 Then
                                foundTaskCommand = Mid(selTaskCommand, S)
                                E = InStr(1, foundTaskCommand, "|")
                                foundTaskCommand = Left(foundTaskCommand, E - 1)
                                canSearch = False

                                If G <> 0 Then
                                    If radioArray_VIS(clxGroupRadioIDArray(G)) = True Then canSearch = True
                                Else
                                    If G = 0 Then canSearch = True
                                End If

                                If canSearch = True Then
                                    ' category
                                    If InStr(1, foundTaskCommand, "cvis") > 0 Then clxGroupArray_CAT_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "cmod") > 0 Then clxGroupArray_CAT_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "cdel") > 0 Then clxGroupArray_CAT_DEL(G) = True

                                    ' items
                                    If InStr(1, foundTaskCommand, "ivis") > 0 Then clxGroupArray_ITEM_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "imod") > 0 Then clxGroupArray_ITEM_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "inew") > 0 Then
                                        clxGroupArray_ITEM_NEW(G) = True
                                        CAN_ADD_NEW_CLX = True
                                    End If
                                    If InStr(1, foundTaskCommand, "idel") > 0 Then clxGroupArray_ITEM_DEL(G) = True
                                    If InStr(1, foundTaskCommand, "iair") > 0 Then clxGroupArray_ITEM_AIR(G) = True
                                End If
                            End If
                        Next j

                        If clxGroupArray_CAT_VIS(G) = False Then QUERY_clxGroup_CAT_VIS = QUERY_clxGroup_CAT_VIS & "" & G & ", "
                        If clxGroupArray_ITEM_VIS(G) = False Then QUERY_clxGroup_ITEM_VIS = QUERY_clxGroup_ITEM_VIS & "" & G & ", "
                    End If
                Next G

                ' visibility: category
                QUERY_clxGroup_CAT_VIS = Trim(QUERY_clxGroup_CAT_VIS)
                If Right(QUERY_clxGroup_CAT_VIS, 1) = "," Then QUERY_clxGroup_CAT_VIS = Left(QUERY_clxGroup_CAT_VIS, Len(QUERY_clxGroup_CAT_VIS) - 1)

                ' visibility: items in category
                QUERY_clxGroup_ITEM_VIS = Trim(QUERY_clxGroup_ITEM_VIS)
                If Right(QUERY_clxGroup_ITEM_VIS, 1) = "," Then QUERY_clxGroup_ITEM_VIS = Left(QUERY_clxGroup_ITEM_VIS, Len(QUERY_clxGroup_ITEM_VIS) - 1)

            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForDatabase_CLX: " & ex.ToString)
        End Try
    End Sub

    Public Sub createBiggestPermissionArrayForDatabase_Voices()

        Dim G As Integer
        Dim thisGroupTitle As String
        Dim thisTaskCode As String

        Dim selTaskCommand As String
        Dim foundTaskCommand As String


        Dim j As Short

        Dim S As Short ' start
        Dim E As Short ' end

        Dim canSearch As Boolean

        Dim uboundValueOfCategory As Integer ' prevent error if empty table

        ' database: voice groups

        Try
            ' reset
            CAN_ADD_NEW_VOICE = False

            Erase voiceGroupArray_CAT_VIS
            Erase voiceGroupArray_CAT_MOD
            Erase voiceGroupArray_CAT_DEL

            Erase voiceGroupArray_ITEM_VIS
            Erase voiceGroupArray_ITEM_MOD
            Erase voiceGroupArray_ITEM_NEW

            Erase voiceGroupArray_ITEM_DEL
            Erase voiceGroupArray_ITEM_AIR


            QUERY_voiceGroup_CAT_VIS = ""
            QUERY_voiceGroup_ITEM_VIS = ""

            If adminUser = True Then
                If voiceGroupArray Is Nothing = True Then
                    uboundValueOfCategory = 0
                Else
                    uboundValueOfCategory = UBound(voiceGroupArray)
                End If

                ReDim Preserve voiceGroupArray_CAT_VIS(uboundValueOfCategory)
                ReDim Preserve voiceGroupArray_CAT_MOD(uboundValueOfCategory)
                ReDim Preserve voiceGroupArray_CAT_DEL(uboundValueOfCategory)

                ReDim Preserve voiceGroupArray_ITEM_VIS(uboundValueOfCategory)
                ReDim Preserve voiceGroupArray_ITEM_MOD(uboundValueOfCategory)
                ReDim Preserve voiceGroupArray_ITEM_NEW(uboundValueOfCategory)
                ReDim Preserve voiceGroupArray_ITEM_DEL(uboundValueOfCategory)
                ReDim Preserve voiceGroupArray_ITEM_AIR(uboundValueOfCategory)

                ' enable non categorized and items from deleted category
                voiceGroupArray_CAT_VIS(0) = True
                voiceGroupArray_CAT_MOD(0) = True
                voiceGroupArray_CAT_DEL(0) = True

                voiceGroupArray_ITEM_VIS(0) = True
                voiceGroupArray_ITEM_MOD(0) = True
                voiceGroupArray_ITEM_NEW(0) = True

                voiceGroupArray_ITEM_DEL(0) = True
                voiceGroupArray_ITEM_AIR(0) = True

                If voiceGroupArray Is Nothing = True Then

                Else
                    For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
                        thisGroupTitle = getAvailableElementString(voiceGroupArray, G)

                        If Len(Trim(thisGroupTitle)) > 0 Then
                            voiceGroupArray_CAT_VIS(G) = True
                            voiceGroupArray_CAT_MOD(G) = True
                            voiceGroupArray_CAT_DEL(G) = True

                            voiceGroupArray_ITEM_VIS(G) = True
                            voiceGroupArray_ITEM_MOD(G) = True
                            voiceGroupArray_ITEM_NEW(G) = True
                            voiceGroupArray_ITEM_DEL(G) = True
                            voiceGroupArray_ITEM_AIR(G) = True
                        End If
                    Next G
                End If

                CAN_ADD_NEW_VOICE = True
                Exit Sub
            End If

            If voiceGroupArray Is Nothing = True Or tempPermissionCommandDataAll_VoiceGroups Is Nothing = True Then

            Else
                ReDim Preserve voiceGroupArray_CAT_VIS(UBound(voiceGroupArray))
                ReDim Preserve voiceGroupArray_CAT_MOD(UBound(voiceGroupArray))
                ReDim Preserve voiceGroupArray_CAT_DEL(UBound(voiceGroupArray))

                ReDim Preserve voiceGroupArray_ITEM_VIS(UBound(voiceGroupArray))
                ReDim Preserve voiceGroupArray_ITEM_MOD(UBound(voiceGroupArray))
                ReDim Preserve voiceGroupArray_ITEM_NEW(UBound(voiceGroupArray))
                ReDim Preserve voiceGroupArray_ITEM_DEL(UBound(voiceGroupArray))
                ReDim Preserve voiceGroupArray_ITEM_AIR(UBound(voiceGroupArray))

                For G = 0 To UBound(voiceGroupArray)
                    thisGroupTitle = getAvailableElementString(voiceGroupArray, G)
                    ' existing group
                    If G = 0 Or Len(Trim(thisGroupTitle)) > 0 Then
                        ' search for group ID in permission command
                        If G > 0 Then
                            thisTaskCode = "ID_" & G
                        Else
                            thisTaskCode = "ID_-1" ' non categorized or songs of deleted category
                        End If

                        For j = 0 To UBound(tempPermissionCommandDataAll_VoiceGroups)
                            selTaskCommand = tempPermissionCommandDataAll_VoiceGroups(j)
                            If Right(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                            foundTaskCommand = ""
                            S = InStr(1, selTaskCommand, thisTaskCode & "~")
                            If S > 0 Then
                                foundTaskCommand = Mid(selTaskCommand, S)
                                E = InStr(1, foundTaskCommand, "|")
                                foundTaskCommand = Left(foundTaskCommand, E - 1)
                                canSearch = False

                                If G <> 0 Then
                                    If radioArray_VIS(voiceGroupRadioIDArray(G)) = True Then canSearch = True
                                Else
                                    If G = 0 Then canSearch = True
                                End If

                                If canSearch = True Then
                                    ' category
                                    If InStr(1, foundTaskCommand, "cvis") > 0 Then voiceGroupArray_CAT_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "cmod") > 0 Then voiceGroupArray_CAT_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "cdel") > 0 Then voiceGroupArray_CAT_DEL(G) = True

                                    ' items
                                    If InStr(1, foundTaskCommand, "ivis") > 0 Then voiceGroupArray_ITEM_VIS(G) = True
                                    If InStr(1, foundTaskCommand, "imod") > 0 Then voiceGroupArray_ITEM_MOD(G) = True
                                    If InStr(1, foundTaskCommand, "inew") > 0 Then
                                        voiceGroupArray_ITEM_NEW(G) = True
                                        CAN_ADD_NEW_VOICE = True
                                    End If
                                    If InStr(1, foundTaskCommand, "idel") > 0 Then voiceGroupArray_ITEM_DEL(G) = True
                                    If InStr(1, foundTaskCommand, "iair") > 0 Then voiceGroupArray_ITEM_AIR(G) = True
                                End If
                            End If
                        Next j

                        If voiceGroupArray_CAT_VIS(G) = False Then QUERY_voiceGroup_CAT_VIS = QUERY_voiceGroup_CAT_VIS & "" & G & ", "
                        If voiceGroupArray_ITEM_VIS(G) = False Then QUERY_voiceGroup_ITEM_VIS = QUERY_voiceGroup_ITEM_VIS & "" & G & ", "
                    End If

                Next G

                ' visibility: category
                QUERY_voiceGroup_CAT_VIS = Trim(QUERY_voiceGroup_CAT_VIS)
                If Right(QUERY_voiceGroup_CAT_VIS, 1) = "," Then QUERY_voiceGroup_CAT_VIS = Left(QUERY_voiceGroup_CAT_VIS, Len(QUERY_voiceGroup_CAT_VIS) - 1)

                ' visibility: items in category
                QUERY_voiceGroup_ITEM_VIS = Trim(QUERY_voiceGroup_ITEM_VIS)
                If Right(QUERY_voiceGroup_ITEM_VIS, 1) = "," Then QUERY_voiceGroup_ITEM_VIS = Left(QUERY_voiceGroup_ITEM_VIS, Len(QUERY_voiceGroup_ITEM_VIS) - 1)
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "createBiggestPermissionArrayForDatabase_Voices: " & ex.ToString)
        End Try
    End Sub

    '	'Public Sub createBiggestPermissionCommand(selArray_Code() As String, selArray_Type() As String)
    '	'On Error GoTo ErrorHandler
    '	'
    '	'    Dim i As Integer
    '	'    Dim thisTaskCode As String
    '	'
    '	'    Dim J As Integer
    '	'    Dim f As Integer
    '	'    Dim G As Integer
    '	'
    '	'    Dim selTaskCommand As String
    '	'    Dim foundTaskCommand As String
    '	'
    '	'    Dim tmpArray_Code() As String
    '	'    Dim tmpArray_Type() As String
    '	'
    '	'    Dim selTaskCommandArray() As String
    '	'
    '	'    Dim this_VIS As String
    '	'    Dim this_OPE As String
    '	'    Dim this_MOD As String
    '	'    Dim this_NEW As String
    '	'    Dim this_DEL As String
    '	'    Dim this_AIR As String
    '	'
    '	'    Dim lastIndex As Integer
    '	'
    '	'    tmpArray_Code = selArray_Code()
    '	'    tmpArray_Type = selArray_Type()
    '	'
    '	'    Erase permissionCommandThisApp
    '	'
    '	'    If (Not tempPermissionCommandThisApp_All) = True Then Exit Sub
    '	'
    '	'    For i = LBound(tmpArray_Code) To UBound(tmpArray_Code)
    '	'        thisTaskCode = getAvailableElementString(tmpArray_Code, CLng(i))
    '	'        If Len(thisTaskCode) > 0 Then
    '	'            this_VIS = "vix"
    '	'            this_OPE = "opx"
    '	'            this_MOD = "mox"
    '	'            this_NEW = "nex"
    '	'            this_DEL = "dex"
    '	'            this_AIR = "aix"
    '	'
    '	'            'search for thisTaskCode
    '	'
    '	'            For J = 0 To UBound(tempPermissionCommandThisApp_All)
    '	'                selTaskCommand = tempPermissionCommandThisApp_All(J)
    '	'                If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"
    '	'                foundTaskCommand = ""
    '	'                f = InStr(1, selTaskCommand, thisTaskCode & "~")
    '	'                If f > 0 Then
    '	'                    foundTaskCommand = Mid$(selTaskCommand, f)
    '	'                    G = InStr(1, foundTaskCommand, "|")
    '	'                    foundTaskCommand = Left$(foundTaskCommand, G - 1)
    '	'                    selTaskCommandArray = Split(foundTaskCommand, "~")
    '	'
    '	'                    If InStr(1, foundTaskCommand, "vis") > 0 Then this_VIS = "vis"
    '	'                    If InStr(1, foundTaskCommand, "ope") > 0 Then this_OPE = "ope"
    '	'                    If InStr(1, foundTaskCommand, "mod") > 0 Then this_MOD = "mod"
    '	'                    If InStr(1, foundTaskCommand, "new") > 0 Then this_NEW = "new"
    '	'                    If InStr(1, foundTaskCommand, "del") > 0 Then this_DEL = "del"
    '	'                    If InStr(1, foundTaskCommand, "air") > 0 Then this_AIR = "air"
    '	'
    '	'                End If
    '	'            Next J
    '	'
    '	'            ' result:
    '	'            ReDim Preserve permissionCommandThisApp(lastIndex)
    '	'            permissionCommandThisApp(lastIndex) = thisTaskCode & "~" & tmpArray_Type(i) & "~" & _
    '	''                                                this_VIS & "~" & _
    '	''                                                this_OPE & "~" & _
    '	''                                                this_MOD & "~" & _
    '	''                                                this_NEW & "~" & _
    '	''                                                this_DEL & "~" & _
    '	''                                                this_AIR
    '	'            lastIndex = lastIndex + 1
    '	'        End If
    '	'    Next i
    '	'
    '	'Exit Sub
    '	'ErrorHandler:
    '	'    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionCommand: " & Err.Number & "  " & Err.description & "  " & Erl)
    '	'End Sub




    '	'*************************************************************************************************************
    '	'*************************************************************************************************************
    '	'*** MODIFY PERMISSION COMMAND IF CREATE NEW CATEGORY
    '	'*************************************************************************************************************
    '	'*************************************************************************************************************

    '	Public Sub modifyPermissionCommandOnCreatingNewCategory(ByRef selFlag As String, ByRef newCategoryID As Integer)
    '		On Error GoTo ErrorHandler

    '		Dim rs As ADODB.Recordset

    '		Dim i As Integer

    '		Dim selDataField As String
    '		Dim query As String

    '		Dim thisUserGroupID As Integer
    '		Dim thisPermissionID As Integer
    '		Dim thisDataCommand As String


    '		' not need for admin
    '		If currentUserID = 0 Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Sub
    '		End If

    '		' none usergroups yet
    '        If userGroupCommandArrayPublic Is Nothing = True Then
    '            'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '            rs = Nothing
    '            Exit Sub
    '        End If

    '		' check frm42netdatabase.conSQLStructures 'defStructureDatabase
    '		If checkSQLDatabase("structure") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Sub
    '		End If

    '		Select Case selFlag
    '			Case "D"
    '				selDataField = "pDat01"
    '			Case "S"
    '				selDataField = "pDat02"
    '			Case "C"
    '				selDataField = "pDat03"
    '			Case "V"
    '				selDataField = "pDat04"
    '		End Select

    '		rs = New ADODB.Recordset
    '		rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient

    '		query = "SELECT " & defPermissionID & ", " & defPermissionSource & ", " & defPermissionSourceID & ", " & selDataField & " FROM " & defTblPermissions & " WHERE " & defPermissionID & " > 1" ' do not update "administrators all"

    '		rs.Open(query, frm42NETDatabase.conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

    '		If rs.RecordCount > 0 Then
    '			For i = 0 To UBound(userGroupCommandArrayPublic)
    '				thisUserGroupID = checkLongNumeric(getAvailableElementString(userGroupCommandArrayPublic, i))

    '				rs.MoveFirst()
    '				rs.Find(defPermissionSourceID & " = " & thisUserGroupID)

    '				If rs.AbsolutePosition > 0 Then
    '					thisPermissionID = rs.Fields(defPermissionID).Value
    '					thisDataCommand = XORDecryption("usergroup", "" & rs.Fields(selDataField).Value)

    '					addFullPermissionToThisCategory(thisPermissionID, selDataField, thisDataCommand, newCategoryID)
    '				End If
    '			Next i
    '		End If

    '		rs.close()
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "modifyPermissionCommandOnCreatingNewCategory: " & Err.Number & "  " & Err.Description & "  " & Erl())
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		CloseConnection("structure", False)
    '	End Sub

    '	Private Sub addFullPermissionToThisCategory(ByRef selPermissionID As Integer, ByRef selDataField As String, ByRef selDataCommand As String, ByRef newID As Integer)
    '		On Error GoTo ErrorHandler

    '		Dim newCommand As String

    '		newCommand = Trim(selDataCommand)
    '		If Len(newCommand) > 0 Then newCommand = newCommand & "|"
    '		newCommand = newCommand & "0~ID_" & newID & "~cVcMcD_iViMiNiDiA~cvis_cmod_cnew_cdel__ivis_imod_inew_idel_iair"
    '		newCommand = XOREncryption("usergroup", newCommand)

    '		executeQuery_SQL("structure", "UPDATE " & defTblPermissions & " SET " & selDataField & " = '" & newCommand & "' WHERE " & defPermissionID & " = " & selPermissionID)

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "addFullPermissionToThisCategory: " & Err.Number & "  " & Err.Description & "  " & Erl())
    '	End Sub
End Module