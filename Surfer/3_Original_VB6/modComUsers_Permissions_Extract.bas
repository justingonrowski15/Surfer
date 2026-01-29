Attribute VB_Name = "modComUsers_Permissions_Extract"
Option Explicit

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
Public PERM_APP_12_mam_flag_R As Boolean    ' added 20120608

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
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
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
    
    If (Not permissionCommandThisApp) = True Then
    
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
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPermissionBooleanValues_01_AdminTools: " & Err.Number & "  " & Err.Description)
End Sub
        
Public Sub setPermissionBooleanValues_02_Player()
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPermissionBooleanValues_02_Player: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_03_PlaylistEditor()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    'reset
    PERM_APP_03_ped_playlist = False
    PERM_APP_03_ped_templates = False
    PERM_APP_03_ped_importexport = False
    PERM_APP_03_ped_view = False
    PERM_APP_03_ped_windows = False
    PERM_APP_03_ped_maintenance = False
    PERM_APP_03_ped_log = False
    
    If adminUser = True Then
        PERM_APP_03_ped_playlist = True
        PERM_APP_03_ped_templates = True
        PERM_APP_03_ped_importexport = True
        PERM_APP_03_ped_view = True
        PERM_APP_03_ped_windows = True
        PERM_APP_03_ped_maintenance = True
        PERM_APP_03_ped_log = True
        
        Exit Sub
    End If
    
    If (Not permissionCommandThisApp) = True Then
    
    Else
        For i = 0 To UBound(permissionCommandThisApp)
            If permissionCommandThisApp(i) = "ped_playlist" Then PERM_APP_03_ped_playlist = True
            If permissionCommandThisApp(i) = "ped_templates" Then PERM_APP_03_ped_templates = True
            If permissionCommandThisApp(i) = "ped_importexport" Then PERM_APP_03_ped_importexport = True
            If permissionCommandThisApp(i) = "ped_view" Then PERM_APP_03_ped_view = True
            If permissionCommandThisApp(i) = "ped_maintenance" Then PERM_APP_03_ped_maintenance = True
            If permissionCommandThisApp(i) = "ped_windows" Then PERM_APP_03_ped_windows = True
            If permissionCommandThisApp(i) = "ped_log" Then PERM_APP_03_ped_log = True
        Next i
    End If
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_03_PlaylistEditor: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_04_Surfer()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    'reset
    PERM_APP_04_sur_browser = False
    PERM_APP_04_sur_browser_admin = False
    PERM_APP_04_sur_fadeeditor = False
    PERM_APP_04_sur_jinglepalette = False
    PERM_APP_04_sur_voiceeditor = False
    
    If adminUser = True Then
        PERM_APP_04_sur_browser = True
        PERM_APP_04_sur_browser_admin = True
        PERM_APP_04_sur_fadeeditor = True
        PERM_APP_04_sur_jinglepalette = True
        PERM_APP_04_sur_voiceeditor = True
        
        Exit Sub
    End If
    
    If (Not permissionCommandThisApp) = True Then
    
    Else
        For i = 0 To UBound(permissionCommandThisApp)
            If permissionCommandThisApp(i) = "sur_browser" Then PERM_APP_04_sur_browser = True
            If permissionCommandThisApp(i) = "sur_browser_admin" Then PERM_APP_04_sur_browser_admin = True
            If permissionCommandThisApp(i) = "sur_fadeeditor" Then PERM_APP_04_sur_fadeeditor = True
            If permissionCommandThisApp(i) = "sur_jinglepalette" Then PERM_APP_04_sur_jinglepalette = True
            If permissionCommandThisApp(i) = "sur_voiceeditor" Then PERM_APP_04_sur_voiceeditor = True
        Next i
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_04_Surfer: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_06_MusicScheduler()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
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
    
    If (Not permissionCommandThisApp) = True Then
    
    Else
        For i = 0 To UBound(permissionCommandThisApp)
            If permissionCommandThisApp(i) = "mus_settings" Then PERM_APP_06_mus_settings = True
            If permissionCommandThisApp(i) = "mus_songs" Then PERM_APP_06_mus_songs = True
            If permissionCommandThisApp(i) = "mus_jingles" Then PERM_APP_06_mus_jingles = True
        Next i
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_06_MusicScheduler: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_08_Commercials()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    'reset
    PERM_APP_08_com_orders = False
    PERM_APP_08_com_sounds = False
    PERM_APP_08_com_newsounds_mam = False
    PERM_APP_08_com_sounds_export = False
    PERM_APP_08_com_database_details = False
    PERM_APP_08_com_dispo = False
    PERM_APP_08_com_dispo_interval = False
    PERM_APP_08_com_dispo_interval_autodispo = False
    PERM_APP_08_com_templatesettings = False
    PERM_APP_08_com_invoices = False
    PERM_APP_08_com_invoices_settings = False
    PERM_APP_08_com_framework = False
    
    If adminUser = True Then
        PERM_APP_08_com_orders = True
        PERM_APP_08_com_sounds = True
        PERM_APP_08_com_newsounds_mam = True
        PERM_APP_08_com_sounds_export = True
        PERM_APP_08_com_database_details = True
        PERM_APP_08_com_dispo = True
        PERM_APP_08_com_dispo_interval = True
        PERM_APP_08_com_dispo_interval_autodispo = True
        PERM_APP_08_com_templatesettings = True
        PERM_APP_08_com_invoices = True
        PERM_APP_08_com_invoices_settings = True
        PERM_APP_08_com_framework = True
        Exit Sub
    End If
    
    If (Not permissionCommandThisApp) = True Then
    
    Else
        For i = 0 To UBound(permissionCommandThisApp)
            If permissionCommandThisApp(i) = "com_orders" Then PERM_APP_08_com_orders = True
            If permissionCommandThisApp(i) = "com_sounds" Then PERM_APP_08_com_sounds = True
            If permissionCommandThisApp(i) = "com_newsounds_mam" Then PERM_APP_08_com_newsounds_mam = True
            If permissionCommandThisApp(i) = "com_sounds_export" Then PERM_APP_08_com_sounds_export = True
            If permissionCommandThisApp(i) = "com_database_details" Then PERM_APP_08_com_database_details = True
            If permissionCommandThisApp(i) = "com_dispo" Then PERM_APP_08_com_dispo = True
            If permissionCommandThisApp(i) = "com_dispo_interval" Then PERM_APP_08_com_dispo_interval = True
            If permissionCommandThisApp(i) = "com_dispo_interval_autodispo" Then PERM_APP_08_com_dispo_interval_autodispo = True
            If permissionCommandThisApp(i) = "com_templatesettings" Then PERM_APP_08_com_templatesettings = True
            If permissionCommandThisApp(i) = "com_invoices" Then PERM_APP_08_com_invoices = True
            If permissionCommandThisApp(i) = "com_invoices_settings" Then PERM_APP_08_com_invoices_settings = True
            If permissionCommandThisApp(i) = "com_framework" Then PERM_APP_08_com_framework = True
        Next i
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_08_Commercials: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_09_News()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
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
    
    If (Not permissionCommandThisApp) = True Then
    
    Else
        For i = 0 To UBound(permissionCommandThisApp)
            If permissionCommandThisApp(i) = "nws_newslist" Then PERM_APP_09_nws_newslist = True
            If permissionCommandThisApp(i) = "nws_edit" Then PERM_APP_09_nws_edit = True
            If permissionCommandThisApp(i) = "nws_blocks" Then PERM_APP_09_nws_blocks = True
            If permissionCommandThisApp(i) = "nws_read" Then PERM_APP_09_nws_read = True
            If permissionCommandThisApp(i) = "nws_voicelist" Then PERM_APP_09_nws_voicelist = True
        Next i
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_09_News: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_10_SimpleCLX()
On Error GoTo ErrorHandler
    
    Dim i As Integer
     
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
    
    If (Not permissionCommandThisApp) = True Then
    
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
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_10_SimpleCLX: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionBooleanValues_12_MAM()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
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
    
    If (Not permissionCommandMAM) = True Then
    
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
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionBooleanValues_12_MAM: " & Err.Number & "  " & Err.Description)
End Sub

'********************************************************************************************
'********************************************************************************************
'*** COMMON
'********************************************************************************************
'********************************************************************************************
Public Sub openThisUserPermissionThisApp(selApp As Integer)
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim query As String
    Dim userGroupsCommand As String
    
    Dim lngStartTime As Long
    
    lngStartTime = GetTickCount
    
    ' check frm42netdatabase.conSQLStructures 'defStructureDatabase
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    query = "SELECT " & defUserUserGroupCommand & " FROM " & defUserTable & _
            " WHERE " & defUserTableID & " = " & currentUserID
    rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    
    
    If rs.RecordCount > 0 Then
        userGroupsCommand = "" & rs(defUserUserGroupCommand)
        
        ' first put all app commands in array: tempPermissionCommandThisApp
        extractUserGroupThisApp selApp, userGroupsCommand
    End If
    
    rs.close
    Set rs = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "openThisUserPermissionThisApp: " & Err.Number & "  " & Err.Description & "  " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

Private Sub extractUserGroupThisApp(selApp As Integer, selCommand As String)
On Error GoTo ErrorHandler
    
    Dim userGroupCommandArray() As String
    Dim i As Integer
    Dim thisUserGroupID As Long
    Dim thisUserGroup As String
    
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
    Dim lastIndex As Integer
    
    'Static prevThisDataCommand_SongCategories As String
    
    ' check frm42netdatabase.conSQLStructures 'defStructureDatabase
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    'defPermissionSource 1=usergroups, 2=user own
    'defPermissionSourceID = ID of group or user own
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    
    field_thisApp = "pApp" & Format(selApp, "00")
    field_Mam = "pApp12"
    field_Data_Radio = "pRad"
    field_Data_SongCategories = "pDat01"
    field_Data_JingleGroup = "pDat02"
    field_Data_ClxGroup = "pDat03"
    field_Data_VoiceGroup = "pDat04"
    
    query = "SELECT " & defPermissionSource & ", " & defPermissionSourceID & ", " & _
            field_thisApp & ", " & _
            field_Mam & ", " & _
            field_Data_Radio & ", " & _
            field_Data_SongCategories & ", " & _
            field_Data_JingleGroup & ", " & _
            field_Data_ClxGroup & ", " & _
            field_Data_VoiceGroup & " " & _
            "FROM " & defTblPermissions
    rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    
    userGroupCommandArray = Split(selCommand, "|")
    
    Erase tempPermissionCommandThisApp_All
    Erase tempPermissionCommandMam_All
    Erase tempPermissionCommandDataAll_Radio
    Erase tempPermissionCommandDataAll_SongCategories
    Erase tempPermissionCommandDataAll_JingleGroups
    Erase tempPermissionCommandDataAll_CLXGroups
    Erase tempPermissionCommandDataAll_VoiceGroups
    
    If (Not userGroupCommandArray) = True Then
        ' do nothing
    Else
        For i = 0 To UBound(userGroupCommandArray)
            thisUserGroupID = checkLongNumeric(userGroupCommandArray(i))
            
            If thisUserGroupID = 1 Then adminUser = True
            
            If thisUserGroupID > 0 Then
                rs.MoveFirst
                rs.Find defPermissionSourceID & " = " & thisUserGroupID
                
                If rs.AbsolutePosition > 0 Then
                    ' application
                    thisAppCommand = XORDecryption("usergroup", "" & rs(field_thisApp))
                    ReDim Preserve tempPermissionCommandThisApp_All(lastIndex)
                    tempPermissionCommandThisApp_All(lastIndex) = thisAppCommand
                    
                    ' mam
                    thisMamCommand = XORDecryption("usergroup", "" & rs(field_Mam))
                    ReDim Preserve tempPermissionCommandMam_All(lastIndex)
                    tempPermissionCommandMam_All(lastIndex) = thisMamCommand
                    
                    ' database: radio
                    thisDataCommand_Radio = XORDecryption("usergroup", "" & rs(field_Data_Radio))
                    ReDim Preserve tempPermissionCommandDataAll_Radio(lastIndex)
                    tempPermissionCommandDataAll_Radio(lastIndex) = thisDataCommand_Radio
                    
                    ' database: songs
                    thisDataCommand_SongCategories = XORDecryption("usergroup", "" & rs(field_Data_SongCategories))
                    ReDim Preserve tempPermissionCommandDataAll_SongCategories(lastIndex)
                    tempPermissionCommandDataAll_SongCategories(lastIndex) = thisDataCommand_SongCategories
                    
                    'If thisDataCommand_SongCategories <> prevThisDataCommand_SongCategories Then Debug.Print "song category permissions changed"
                    'prevThisDataCommand_SongCategories = thisDataCommand_SongCategories
                    
                    ' database: jingles
                    thisDataCommand_JingleGroups = XORDecryption("usergroup", "" & rs(field_Data_JingleGroup))
                    ReDim Preserve tempPermissionCommandDataAll_JingleGroups(lastIndex)
                    tempPermissionCommandDataAll_JingleGroups(lastIndex) = thisDataCommand_JingleGroups
                    
                    ' database: clx
                    thisDataCommand_ClxGroups = XORDecryption("usergroup", "" & rs(field_Data_ClxGroup))
                    ReDim Preserve tempPermissionCommandDataAll_CLXGroups(lastIndex)
                    tempPermissionCommandDataAll_CLXGroups(lastIndex) = thisDataCommand_ClxGroups
                    
                    ' database: voices
                    thisDataCommand_VoiceGroups = XORDecryption("usergroup", "" & rs(field_Data_VoiceGroup))
                    ReDim Preserve tempPermissionCommandDataAll_VoiceGroups(lastIndex)
                    tempPermissionCommandDataAll_VoiceGroups(lastIndex) = thisDataCommand_VoiceGroups
                    
                    lastIndex = lastIndex + 1
                End If
            End If
        Next i
    End If
    
    rs.close
    Set rs = Nothing
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "extractUserGroupThisApp: " & Err.Number & "  " & Err.Description & "  " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

'*********************************************************************************
'*********************************************************************************
'*** application
'*********************************************************************************
'*********************************************************************************
Public Sub createBiggestPermissionArrayForThisAppication(selArray_Code() As String)
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim thisTaskCode As String
    
    Dim j As Integer
    Dim f As Integer
    Dim G As Integer
    
    Dim selTaskCommand As String
    Dim foundTaskCommand As String
    
    Dim tmpArray_Code() As String
    
    Dim this_VIS As String
    
    Dim lastIndex As Integer
    
    tmpArray_Code = selArray_Code()
    
    Erase permissionCommandThisApp

    If (Not tempPermissionCommandThisApp_All) = True Then Exit Sub
    
    For i = LBound(tmpArray_Code) To UBound(tmpArray_Code)
        thisTaskCode = getAvailableElementString(tmpArray_Code, CLng(i))
        If Len(thisTaskCode) > 0 Then
            this_VIS = "vix"
            
            'search for thisTaskCode
            For j = 0 To UBound(tempPermissionCommandThisApp_All)
                selTaskCommand = tempPermissionCommandThisApp_All(j)
                If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                foundTaskCommand = ""
                f = InStr(1, selTaskCommand, thisTaskCode & "~")
                If f > 0 Then
                    foundTaskCommand = Mid$(selTaskCommand, f)
                    G = InStr(1, foundTaskCommand, "|")
                    foundTaskCommand = Left$(foundTaskCommand, G - 1)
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

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForThisAppication: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub createBiggestPermissionArrayForMAM()
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim thisTaskCode As String
    
    Dim j As Integer
    Dim f As Integer
    Dim G As Integer
    
    Dim selTaskCommand As String
    Dim foundTaskCommand As String
    
    Dim tmpArray_Code() As String
    
    Dim this_VIS As String
    
    Dim lastIndex As Integer
    
    tmpArray_Code = permission_code_12_Mam()
    
    Erase permissionCommandMAM

    If (Not tempPermissionCommandMam_All) = True Then Exit Sub
    
    For i = LBound(tmpArray_Code) To UBound(tmpArray_Code)
        thisTaskCode = getAvailableElementString(tmpArray_Code, CLng(i))
        If Len(thisTaskCode) > 0 Then
            this_VIS = "vix"
            
            'search for thisTaskCode
            For j = 0 To UBound(tempPermissionCommandMam_All)
                selTaskCommand = tempPermissionCommandMam_All(j)
                If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|" ' if last command
                foundTaskCommand = ""
                f = InStr(1, selTaskCommand, thisTaskCode & "~")
                If f > 0 Then
                    foundTaskCommand = Mid$(selTaskCommand, f)
                    G = InStr(1, foundTaskCommand, "|")
                    foundTaskCommand = Left$(foundTaskCommand, G - 1)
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

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForMAM: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub createBiggestPermissionArrayForDatabase_Radio()
On Error GoTo ErrorHandler
    
    Dim G As Long
    Dim thisGroupTitle As String
    Dim thisTaskCode As String

    Dim selTaskCommand As String
    Dim foundTaskCommand As String


    Dim j As Integer

    Dim S As Integer    ' start
    Dim E As Integer    ' end

    ' discover, does all radios have right
    Dim existingRadios As Integer
    Dim enabledRadios As Integer
    
    Dim commonCategoriesFound As Boolean
     
    If adminUser = True Then
        ReDim Preserve radioArray_VIS(UBound(radioArray))
        
        For G = LBound(radioArray) To UBound(radioArray)
            thisGroupTitle = getAvailableElementString(radioArray, G)
            If Len(Trim$(thisGroupTitle)) > 0 Then
                radioArray_VIS(G) = True
            End If
        Next G
        
        radioArray_VIS(0) = True
        
        'WriteLog "radio: " & UBound(radioArray) & " " & UBound(radioArray_VIS)
        'WriteLog "height/width" & defNonClientHeight & " " & defNonClinetWidth
        
        Exit Sub
    End If

    If (Not radioArray) = True Or (Not tempPermissionCommandDataAll_Radio) = True Then
        'WriteLog "tempPerm"
    Else
        
        ' reset
        
        Erase radioArray_VIS
        ReDim Preserve radioArray_VIS(UBound(radioArray))
        radioArray_VIS(0) = False
      
        For G = 0 To UBound(radioArray)
            thisGroupTitle = getAvailableElementString(radioArray, G)
            ' existing group
            If Len(Trim$(thisGroupTitle)) > 0 Then
                existingRadios = existingRadios + 1
                ' search for group ID in permission command
                thisTaskCode = "ID_" & G
                For j = 0 To UBound(tempPermissionCommandDataAll_Radio)
                    selTaskCommand = tempPermissionCommandDataAll_Radio(j)
                    If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"  ' if last command
                    foundTaskCommand = ""
                    S = InStr(1, selTaskCommand, thisTaskCode & "~")
                    If S > 0 Then
                        foundTaskCommand = Mid$(selTaskCommand, S)
                        E = InStr(1, foundTaskCommand, "|")
                        foundTaskCommand = Left$(foundTaskCommand, E - 1)
                        
                        ' category
                        If InStr(1, foundTaskCommand, "vis") > 0 Then radioArray_VIS(G) = True
                    End If
                    
                    If InStr(1, selTaskCommand, "100~ID_0~V~vis") > 0 Then commonCategoriesFound = True
                Next j
            End If
        Next G
        
        'Debug.Print existingRadios & " " & commonCategoriesFound
        
        ' detect if 'Kozos kategoriak' found
        If existingRadios > 0 And commonCategoriesFound = True Then
            radioArray_VIS(0) = True
        End If
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForDatabase_Radio: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Function foundFirstEnabledRadio() As Long
On Error GoTo ErrorHandler
    
    Dim r As Long
    Dim thisRadio As String
    
    For r = LBound(radioArray) To UBound(radioArray)
        thisRadio = getAvailableElementString(radioArray, r)
        If Len(thisRadio) > 0 Then
            If radioArray_VIS(r) = True Then
                foundFirstEnabledRadio = r
                Exit Function
            End If
        End If
    Next r
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "foundFirstEnabledRadio: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Sub createBiggestPermissionArrayForDatabase_Songs()
On Error GoTo ErrorHandler
    
    Dim G As Long
    Dim thisGroupTitle As String
    Dim thisTaskCode As String

    Dim selTaskCommand As String
    Dim foundTaskCommand As String

    Dim j As Integer

    Dim S As Integer    ' start
    Dim E As Integer    ' end
    
    Dim canSearch As Boolean
    
    Dim uboundValueOfCategory As Long   ' prevent error if empty table
    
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
        If (Not songCategoryArray) = True Then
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
        
        If (Not songCategoryArray) = True Then
        
        Else
        
            For G = LBound(songCategoryArray) To UBound(songCategoryArray)
                thisGroupTitle = getAvailableElementString(songCategoryArray, G)
                
                If Len(Trim$(thisGroupTitle)) > 0 Then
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
    

    If (Not songCategoryArray) = True Or (Not tempPermissionCommandDataAll_SongCategories) = True Then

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
            If G = 0 Or Len(Trim$(thisGroupTitle)) > 0 Then
                ' search for group ID in permission command
                If G > 0 Then
                    thisTaskCode = "ID_" & G
                Else
                    thisTaskCode = "ID_-1"  ' non categorized or songs of deleted category
                End If

                For j = 0 To UBound(tempPermissionCommandDataAll_SongCategories)
                    selTaskCommand = tempPermissionCommandDataAll_SongCategories(j)
                    If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"  ' if last command
                    foundTaskCommand = ""
                    S = InStr(1, selTaskCommand, thisTaskCode & "~")
                    If S > 0 Then
                        foundTaskCommand = Mid$(selTaskCommand, S)
                        E = InStr(1, foundTaskCommand, "|")
                        foundTaskCommand = Left$(foundTaskCommand, E - 1)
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
        QUERY_songCategory_CAT_VIS = Trim$(QUERY_songCategory_CAT_VIS)
        If Right$(QUERY_songCategory_CAT_VIS, 1) = "," Then QUERY_songCategory_CAT_VIS = Left$(QUERY_songCategory_CAT_VIS, Len(QUERY_songCategory_CAT_VIS) - 1)
        
        ' visibility: items in category
        QUERY_songCategory_ITEM_VIS = Trim$(QUERY_songCategory_ITEM_VIS)
        If Right$(QUERY_songCategory_ITEM_VIS, 1) = "," Then QUERY_songCategory_ITEM_VIS = Left$(QUERY_songCategory_ITEM_VIS, Len(QUERY_songCategory_ITEM_VIS) - 1)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForDatabase_Songs: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub createBiggestPermissionArrayForDatabase_Jingles()
On Error GoTo ErrorHandler
    
    Dim G As Long
    Dim thisGroupTitle As String
    Dim thisTaskCode As String

    Dim selTaskCommand As String
    Dim foundTaskCommand As String


    Dim j As Integer

    Dim S As Integer    ' start
    Dim E As Integer    ' end
    
    Dim canSearch As Boolean
    
    Dim uboundValueOfCategory As Long   ' prevent error if empty table
    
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
        If (Not jingleGroupArray) = True Then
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
        
        If (Not jingleGroupArray) = True Then
        
        Else
            For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
                thisGroupTitle = getAvailableElementString(jingleGroupArray, G)
                
                If Len(Trim$(thisGroupTitle)) > 0 Then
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

    If (Not jingleGroupArray) = True Or (Not tempPermissionCommandDataAll_JingleGroups) = True Then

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
            If G = 0 Or Len(Trim$(thisGroupTitle)) > 0 Then
                ' search for group ID in permission command
                If G > 0 Then
                    thisTaskCode = "ID_" & G
                Else
                    thisTaskCode = "ID_-1"  ' non categorized or songs of deleted category
                End If
                'Debug.Print thisTaskCode
                For j = 0 To UBound(tempPermissionCommandDataAll_JingleGroups)
                    selTaskCommand = tempPermissionCommandDataAll_JingleGroups(j)
                    If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"  ' if last command
                    foundTaskCommand = ""
                    S = InStr(1, selTaskCommand, thisTaskCode & "~")
                    If S > 0 Then
                        foundTaskCommand = Mid$(selTaskCommand, S)
                        E = InStr(1, foundTaskCommand, "|")
                        foundTaskCommand = Left$(foundTaskCommand, E - 1)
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
        QUERY_jingleGroup_CAT_VIS = Trim$(QUERY_jingleGroup_CAT_VIS)
        If Right$(QUERY_jingleGroup_CAT_VIS, 1) = "," Then QUERY_jingleGroup_CAT_VIS = Left$(QUERY_jingleGroup_CAT_VIS, Len(QUERY_jingleGroup_CAT_VIS) - 1)
        
        ' visibility: items in category
        QUERY_jingleGroup_ITEM_VIS = Trim$(QUERY_jingleGroup_ITEM_VIS)
        If Right$(QUERY_jingleGroup_ITEM_VIS, 1) = "," Then QUERY_jingleGroup_ITEM_VIS = Left$(QUERY_jingleGroup_ITEM_VIS, Len(QUERY_jingleGroup_ITEM_VIS) - 1)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForDatabase_Jingles: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub createBiggestPermissionArrayForDatabase_CLX()
On Error GoTo ErrorHandler
    
    Dim G As Long
    Dim thisGroupTitle As String
    Dim thisTaskCode As String

    Dim selTaskCommand As String
    Dim foundTaskCommand As String


    Dim j As Integer

    Dim S As Integer    ' start
    Dim E As Integer    ' end
    
    Dim canSearch As Boolean
    
    Dim uboundValueOfCategory As Long   ' prevent error if empty table
    
    ' reset
    CAN_ADD_NEW_CLX = False
    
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
        If (Not clxGroupArray) = True Then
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
        
        If (Not clxGroupArray) = True Then
        
        Else
            For G = LBound(clxGroupArray) To UBound(clxGroupArray)
                thisGroupTitle = getAvailableElementString(clxGroupArray, G)
                
                If Len(Trim$(thisGroupTitle)) > 0 Then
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

    If (Not clxGroupArray) = True Or (Not tempPermissionCommandDataAll_CLXGroups) = True Then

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
            If G = 0 Or Len(Trim$(thisGroupTitle)) > 0 Then
                ' search for group ID in permission command
                If G > 0 Then
                    thisTaskCode = "ID_" & G
                Else
                    thisTaskCode = "ID_-1"  ' non categorized or songs of deleted category
                End If

                For j = 0 To UBound(tempPermissionCommandDataAll_CLXGroups)
                    selTaskCommand = tempPermissionCommandDataAll_CLXGroups(j)
                    If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"  ' if last command
                    foundTaskCommand = ""
                    S = InStr(1, selTaskCommand, thisTaskCode & "~")
                    If S > 0 Then
                        foundTaskCommand = Mid$(selTaskCommand, S)
                        E = InStr(1, foundTaskCommand, "|")
                        foundTaskCommand = Left$(foundTaskCommand, E - 1)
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
        QUERY_clxGroup_CAT_VIS = Trim$(QUERY_clxGroup_CAT_VIS)
        If Right$(QUERY_clxGroup_CAT_VIS, 1) = "," Then QUERY_clxGroup_CAT_VIS = Left$(QUERY_clxGroup_CAT_VIS, Len(QUERY_clxGroup_CAT_VIS) - 1)
        
        ' visibility: items in category
        QUERY_clxGroup_ITEM_VIS = Trim$(QUERY_clxGroup_ITEM_VIS)
        If Right$(QUERY_clxGroup_ITEM_VIS, 1) = "," Then QUERY_clxGroup_ITEM_VIS = Left$(QUERY_clxGroup_ITEM_VIS, Len(QUERY_clxGroup_ITEM_VIS) - 1)

    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForDatabase_CLX: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub createBiggestPermissionArrayForDatabase_Voices()
On Error GoTo ErrorHandler
    
    Dim G As Long
    Dim thisGroupTitle As String
    Dim thisTaskCode As String

    Dim selTaskCommand As String
    Dim foundTaskCommand As String


    Dim j As Integer

    Dim S As Integer    ' start
    Dim E As Integer    ' end
    
    Dim canSearch As Boolean
    
    Dim uboundValueOfCategory As Long   ' prevent error if empty table

    ' database: voice groups
    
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
        If (Not voiceGroupArray) = True Then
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
        
        If (Not voiceGroupArray) = True Then
        
        Else
            For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
                thisGroupTitle = getAvailableElementString(voiceGroupArray, G)
                
                If Len(Trim$(thisGroupTitle)) > 0 Then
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

    If (Not voiceGroupArray) = True Or (Not tempPermissionCommandDataAll_VoiceGroups) = True Then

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
            If G = 0 Or Len(Trim$(thisGroupTitle)) > 0 Then
                ' search for group ID in permission command
                If G > 0 Then
                    thisTaskCode = "ID_" & G
                Else
                    thisTaskCode = "ID_-1"  ' non categorized or songs of deleted category
                End If
                
                For j = 0 To UBound(tempPermissionCommandDataAll_VoiceGroups)
                    selTaskCommand = tempPermissionCommandDataAll_VoiceGroups(j)
                    If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"  ' if last command
                    foundTaskCommand = ""
                    S = InStr(1, selTaskCommand, thisTaskCode & "~")
                    If S > 0 Then
                        foundTaskCommand = Mid$(selTaskCommand, S)
                        E = InStr(1, foundTaskCommand, "|")
                        foundTaskCommand = Left$(foundTaskCommand, E - 1)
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
        QUERY_voiceGroup_CAT_VIS = Trim$(QUERY_voiceGroup_CAT_VIS)
        If Right$(QUERY_voiceGroup_CAT_VIS, 1) = "," Then QUERY_voiceGroup_CAT_VIS = Left$(QUERY_voiceGroup_CAT_VIS, Len(QUERY_voiceGroup_CAT_VIS) - 1)
        
        ' visibility: items in category
        QUERY_voiceGroup_ITEM_VIS = Trim$(QUERY_voiceGroup_ITEM_VIS)
        If Right$(QUERY_voiceGroup_ITEM_VIS, 1) = "," Then QUERY_voiceGroup_ITEM_VIS = Left$(QUERY_voiceGroup_ITEM_VIS, Len(QUERY_voiceGroup_ITEM_VIS) - 1)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionArrayForDatabase_Voices: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

'Public Sub createBiggestPermissionCommand(selArray_Code() As String, selArray_Type() As String)
'On Error GoTo ErrorHandler
'
'    Dim i As Integer
'    Dim thisTaskCode As String
'
'    Dim J As Integer
'    Dim f As Integer
'    Dim G As Integer
'
'    Dim selTaskCommand As String
'    Dim foundTaskCommand As String
'
'    Dim tmpArray_Code() As String
'    Dim tmpArray_Type() As String
'
'    Dim selTaskCommandArray() As String
'
'    Dim this_VIS As String
'    Dim this_OPE As String
'    Dim this_MOD As String
'    Dim this_NEW As String
'    Dim this_DEL As String
'    Dim this_AIR As String
'
'    Dim lastIndex As Integer
'
'    tmpArray_Code = selArray_Code()
'    tmpArray_Type = selArray_Type()
'
'    Erase permissionCommandThisApp
'
'    If (Not tempPermissionCommandThisApp_All) = True Then Exit Sub
'
'    For i = LBound(tmpArray_Code) To UBound(tmpArray_Code)
'        thisTaskCode = getAvailableElementString(tmpArray_Code, CLng(i))
'        If Len(thisTaskCode) > 0 Then
'            this_VIS = "vix"
'            this_OPE = "opx"
'            this_MOD = "mox"
'            this_NEW = "nex"
'            this_DEL = "dex"
'            this_AIR = "aix"
'
'            'search for thisTaskCode
'
'            For J = 0 To UBound(tempPermissionCommandThisApp_All)
'                selTaskCommand = tempPermissionCommandThisApp_All(J)
'                If Right$(selTaskCommand, 1) <> "|" Then selTaskCommand = selTaskCommand & "|"
'                foundTaskCommand = ""
'                f = InStr(1, selTaskCommand, thisTaskCode & "~")
'                If f > 0 Then
'                    foundTaskCommand = Mid$(selTaskCommand, f)
'                    G = InStr(1, foundTaskCommand, "|")
'                    foundTaskCommand = Left$(foundTaskCommand, G - 1)
'                    selTaskCommandArray = Split(foundTaskCommand, "~")
'
'                    If InStr(1, foundTaskCommand, "vis") > 0 Then this_VIS = "vis"
'                    If InStr(1, foundTaskCommand, "ope") > 0 Then this_OPE = "ope"
'                    If InStr(1, foundTaskCommand, "mod") > 0 Then this_MOD = "mod"
'                    If InStr(1, foundTaskCommand, "new") > 0 Then this_NEW = "new"
'                    If InStr(1, foundTaskCommand, "del") > 0 Then this_DEL = "del"
'                    If InStr(1, foundTaskCommand, "air") > 0 Then this_AIR = "air"
'
'                End If
'            Next J
'
'            ' result:
'            ReDim Preserve permissionCommandThisApp(lastIndex)
'            permissionCommandThisApp(lastIndex) = thisTaskCode & "~" & tmpArray_Type(i) & "~" & _
'                                                this_VIS & "~" & _
'                                                this_OPE & "~" & _
'                                                this_MOD & "~" & _
'                                                this_NEW & "~" & _
'                                                this_DEL & "~" & _
'                                                this_AIR
'            lastIndex = lastIndex + 1
'        End If
'    Next i
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("SETTINGS - ERR", "createBiggestPermissionCommand: " & Err.Number & "  " & Err.description & "  " & Erl)
'End Sub




'*************************************************************************************************************
'*************************************************************************************************************
'*** MODIFY PERMISSION COMMAND IF CREATE NEW CATEGORY
'*************************************************************************************************************
'*************************************************************************************************************
    
Public Sub modifyPermissionCommandOnCreatingNewCategory(selFlag As String, newCategoryID As Long)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    Dim i As Long
    
    Dim selDataField As String
    Dim query As String
    
    Dim thisUserGroupID As Long
    Dim thisPermissionID As Long
    Dim thisDataCommand As String
    
    'Debug.Print "modifyPermissionCommandOnCreatingNewCategory: "
    'Debug.Print "" & selFlag & " " & newCategoryID
    
    ' not need for admin
    If currentUserID = 0 Then
        Set rs = Nothing
        Exit Sub
    End If
    
    ' none usergroups yet
    If (Not userGroupCommandArrayPublic) = True Then
        Set rs = Nothing
        Exit Sub
    End If
    
    ' check frm42netdatabase.conSQLStructures 'defStructureDatabase
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Select Case selFlag
        Case "D"
            selDataField = "pDat01"
        Case "S"
            selDataField = "pDat02"
        Case "C"
            selDataField = "pDat03"
        Case "V"
            selDataField = "pDat04"
    End Select
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    
    query = "SELECT " & defPermissionID & ", " & defPermissionSource & ", " & defPermissionSourceID & ", " & _
            selDataField & " FROM " & defTblPermissions & " WHERE " & defPermissionID & " > 1" ' do not update "administrators all"
    
    rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        For i = 0 To UBound(userGroupCommandArrayPublic)
            thisUserGroupID = checkLongNumeric(getAvailableElementString(userGroupCommandArrayPublic, i))
            
            rs.MoveFirst
            rs.Find defPermissionSourceID & " = " & thisUserGroupID
            
            If rs.AbsolutePosition > 0 Then
                thisPermissionID = rs(defPermissionID)
                thisDataCommand = XORDecryption("usergroup", "" & rs(selDataField))
                
                addFullPermissionToThisCategory thisPermissionID, selDataField, thisDataCommand, newCategoryID
            End If
        Next i
    End If
        
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "modifyPermissionCommandOnCreatingNewCategory: " & Err.Number & "  " & Err.Description & "  " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

Private Sub addFullPermissionToThisCategory(selPermissionID As Long, selDataField As String, selDataCommand As String, newID As Long)
On Error GoTo ErrorHandler
    
    Dim newCommand As String
    
    newCommand = Trim$(selDataCommand)
    If Len(newCommand) > 0 Then newCommand = newCommand & "|"
    newCommand = newCommand & "0~ID_" & newID & "~cVcMcD_iViMiNiDiA~cvis_cmod_cnew_cdel__ivis_imod_inew_idel_iair"
    newCommand = XOREncryption("usergroup", newCommand)
    
    executeQuery_SQL "structure", "UPDATE " & defTblPermissions & " SET " & selDataField & " = '" & newCommand & "' WHERE " & defPermissionID & " = " & selPermissionID
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addFullPermissionToThisCategory: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

    
    
