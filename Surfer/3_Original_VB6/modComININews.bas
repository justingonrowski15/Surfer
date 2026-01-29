Attribute VB_Name = "modComININews"
Option Explicit

Public Const INIFileName = "c:\42Player\INITIAL\42News.ini"
Public Const INIFileNameCommon = "c:\42Player\INITIAL\42player.ini"
Public Const INIFileNameExternal = "c:\42Player\INITIAL\42External.ini"
Public Const INIFileNameAds = "c:\42Player\INITIAL\42Ads.ini"
Public Const INIFileNameImages = "c:\42Player\INITIAL\42Image.ini"




'Reading String Values
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias _
"GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal _
lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, _
ByVal nSize As Long, ByVal lpFileName As String) As Long

Private Declare Function WritePrivateProfileString Lib "kernel32" Alias _
"WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal _
lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long


Function sReadINI(sAppName As String, sKeyName As _
           String, sFileName As String) As String
     Dim sReturn As String
     sReturn = String(255, Chr(0))
     sReadINI = Left(sReturn, GetPrivateProfileString(sAppName, ByVal sKeyName, "", sReturn, Len(sReturn), sFileName))
End Function

Public Function sWriteINI(sAppName As String, sKeyName As _
           String, writeText As String)
    Dim result As Integer
    result = WritePrivateProfileString(sAppName, sKeyName, writeText, INIFileName)
End Function

Public Function sWriteINI2(sAppName As String, sKeyName As _
           String, writeText As String, sFileName As String)
    Dim result As Integer
           
    result = WritePrivateProfileString(sAppName, sKeyName, writeText, sFileName)
End Function

Public Sub readIniStartup()
On Error GoTo ErrorHandler

      defApplicationPath = sReadINI("App", "Path", INIFileNameCommon)
      defCommonPath = sReadINI("App", "CommonPath", INIFileNameCommon)
      defExtAppPath = sReadINI("App", "ExtPath", INIFileNameCommon)
      defAccessViaInternet = checkNumeric(sReadINI("App", "WAN", INIFileNameCommon))
      defAccessRemotehost = sReadINI("App", "RemoteHost", INIFileNameCommon)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readIniStartup: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub readIniExternal()
On Error GoTo ErrorHandler

      defExtAppPath = sReadINI("App", "ExtPath", INIFileNameExternal)
      defExtSoundPath = sReadINI("App", "ExtSoundPath", INIFileNameExternal)
      
      'voice stuffs
      defExtVoicePath = sReadINI("ExtVoices", "Path", INIFileNameExternal)
      defExtVoiceExt = sReadINI("ExtVoices", "Extension", INIFileNameExternal)
      
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "readIniExternal: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub readINICommon()
On Error GoTo ErrorHandler
        
        ' options
        defCheckExisting = sReadINI("Options", "CheckExisting", INIFileNameCommon)
        defScrollable = sReadINI("Options", "Scroll", INIFileNameCommon)
        defShowError = checkNumeric(sReadINI("Options", "ShowError", INIFileName))
        
        'voice stuffs
        defVoiceHead = sReadINI("Voices", "Head", INIFileNameCommon)
        defVoicePath = sReadINI("Voices", "Path", INIFileNameCommon)
        defVoiceExt = sReadINI("Voices", "Extension", INIFileNameCommon)
        defCLXInTime = sReadINI("Complex", "CLXInTime", INIFileNameCommon)
        defNextCLXInTime = sReadINI("Complex", "nextCLXInTime", INIFileNameCommon)
        
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Ads readINICommon: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub readINIRecorder()
On Error GoTo ErrorHandler
        
        
        defEncoderType = sReadINI("VoiceRecorder", "EncoderType", INIFileNameCommon)
        defEncoderBitrate = checkNumeric(sReadINI("VoiceRecorder", "EncoderBitrate", INIFileNameCommon))
        defEncoderSampleRate = checkNumeric(sReadINI("VoiceRecorder", "EncoderSampleRate", INIFileNameCommon))
        defEncoderMode = sReadINI("VoiceRecorder", "EncoderMode", INIFileNameCommon)
        defEncoderExtension = sReadINI("VoiceRecorder", "EncoderExtension", INIFileNameCommon)
        defEncoderPath = sReadINI("VoiceRecorder", "Path", INIFileNameCommon)
        defEncoderTitle = sReadINI("VoiceRecorder", "EncoderTitle", INIFileNameCommon)
        
        defRecorderResolution = checkNumeric(sReadINI("VoiceRecorder", "RecorderResolution", INIFileNameCommon))
        defRecorderMode = checkNumeric(sReadINI("VoiceRecorder", "RecorderMode", INIFileNameCommon))
        defRecorderSampleRate = checkNumeric(sReadINI("VoiceRecorder", "RecorderSampleRate", INIFileNameCommon))
        
        'defRecorderShowPeek = sReadINI("VoiceRecorder", "ShowPeek", INIFileNameCommon)
        
        'defVoiceEditorApp = sReadINI("VoiceRecorder", "Editor", INIFileNameCommon)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readINIRecorder: " & Err.Number & "  " & Err.Description & "  " & Erl)
    Resume Next
End Sub

Public Sub readINIVU()
On Error GoTo ErrorHandler

        defVUplayerSndCrd = checkNumeric(sReadINI("VUmeter", "Player", INIFileNameCommon))
        defVUSwitchSndCrd = checkNumeric(sReadINI("VUmeter", "Switch", INIFileNameCommon))
        defVUPflSndCrd = checkNumeric(sReadINI("VUmeter", "PFL", INIFileNameCommon))
        defVUVoiceSndCrd = checkNumeric(sReadINI("VUmeter", "Voice", INIFileNameCommon))
        defVURecordSndCrd = checkNumeric(sReadINI("VUmeter", "Record", INIFileNameCommon))

        defVUplayerSndCrdInput = checkNumeric(sReadINI("VUmeter", "PlayerInput", INIFileNameCommon))
        defVUSwitchSndCrdInput = checkNumeric(sReadINI("VUmeter", "SwitchInput", INIFileNameCommon))
        defVUPflSndCrdInput = checkNumeric(sReadINI("VUmeter", "PFLInput", INIFileNameCommon))
        defVUVoiceSndCrdInput = checkNumeric(sReadINI("VUmeter", "VoiceInput", INIFileNameCommon))
        defVURecordSndCrdInput = checkNumeric(sReadINI("VUmeter", "RecordInput", INIFileNameCommon))
        
        defVuPositionX = checkNumeric(sReadINI("VUmeter", "VuPositionX", INIFileNameCommon))
        defVuPositionY = checkNumeric(sReadINI("VUmeter", "VuPositionY", INIFileNameCommon))
             
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readINIVU: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub readININews(isMainEditor As Boolean, callerFrm As Form)
On Error GoTo ErrorHandler
    
    Dim appWidth As Long
    Dim appHeight As Long
    
    Dim recordFormWidth As Long
    Dim recordFormHeight As Long

    If isMainEditor = True Then
        With callerFrm
            appWidth = checkNumeric(sReadINI("Enviroment", "Width", INIFileName))
            appHeight = checkNumeric(sReadINI("Enviroment", "Height", INIFileName))
        
            If appWidth < 11640 Then
                .Width = 11640
            Else
                .Width = appWidth
            End If
            
            If appHeight < 8490 Then
                .Height = 8490
            Else
                .Height = appHeight
            End If
        End With
    End If
    
    defRecordEnabled = checkNumeric(sReadINI("Options", "Record", INIFileName))
    
    selNewsGroup = checkNumeric(sReadINI("Group", "Feeds", INIFileName))
    selVoiceGroup = checkNumeric(sReadINI("Group", "Voices", INIFileName))
    
    defShowNewsItemCount = checkNumeric(sReadINI("List", "Feeds", INIFileName))
    defShowVoiceItemCount = checkNumeric(sReadINI("List", "Voices", INIFileName))
    
    defShowPrefix = checkNumeric(sReadINI("List", "ShowPrefix", INIFileName))
    
    defPrintDispoMainHeader = sReadINI("Print", "MainHeader", INIFileName)
    defPrintDispoSubHeader1 = sReadINI("Print", "SubHeader1", INIFileName)
    defPrintDispoSubHeader2 = sReadINI("Print", "SubHeader2", INIFileName)
    
    defPrintDispoShowBlockTitle = checkNumeric(sReadINI("Print", "ShowBlockTitle", INIFileName))
    defPrintDispoShowBlockTime = checkNumeric(sReadINI("Print", "ShowBlockTime", INIFileName))
    defPrintDispoShowUserID = checkNumeric(sReadINI("Print", "ShowUserID", INIFileName))
    defPrintDispoShowNewsTitle = checkNumeric(sReadINI("Print", "ShowNewsTitle", INIFileName))
    
    defPrintTMPPath = defEncoderPath 'sReadINI("Print", "TMPPath", INIFileName)
    defWordProcessorApp = sReadINI("Print", "WordApp", INIFileName)
    
    defTextFontType = sReadINI("Edit", "FontType", INIFileName)
    defTextFontSize = checkNumeric(sReadINI("Edit", "FontSize", INIFileName))
    
    defRecordFormLeftPosition = checkNumeric(sReadINI("Record", "LeftPos", INIFileName))
    defRecordFormTopPosition = checkNumeric(sReadINI("Record", "TopPos", INIFileName))
    
    recordFormWidth = checkNumeric(sReadINI("Record", "Width", INIFileName))
    recordFormHeight = checkNumeric(sReadINI("Record", "Height", INIFileName))

    If recordFormWidth >= 5865 Then
       defRecordFormWidth = recordFormWidth
    Else
       defRecordFormWidth = 5865
    End If
    
    If recordFormHeight >= 6165 Then
       defRecordFormHeight = recordFormHeight
    Else
       defRecordFormHeight = 6165
    End If
    
    defStatisticInDispoFormLeftPosition = checkNumeric(sReadINI("StatInDispo", "LeftPos", INIFileName))
    defStatisticInDispoFormTopPosition = checkNumeric(sReadINI("StatInDispo", "TopPos", INIFileName))
    
    defStatisticOnAirFormLeftPosition = checkNumeric(sReadINI("StatOnAir", "LeftPos", INIFileName))
    defStatisticOnAirFormTopPosition = checkNumeric(sReadINI("StatOnAir", "TopPos", INIFileName))
    
    defRecorderSndCrdPFL = checkNumeric(sReadINI("Soundcards", "SndCrdPFL", INIFileName))
    defRecorderSndCrd = checkNumeric(sReadINI("Soundcards", "SndCrdRecord", INIFileName))
    defRecorderInput = checkNumeric(sReadINI("Soundcards", "RecordInput", INIFileName))
    defRecorderInputVolume = checkNumeric(sReadINI("Soundcards", "InputVolume", INIFileName))
    
'        ' dialog
    defSoundBrowserPath = sReadINI("Browser", "Path", INIFileName)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Ads readININews: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub readINIImages()
On Error GoTo ErrorHandler
    
    
    
    defNewsImagesBrowserPath = sReadINI("Browser", "Path", defCommonSettingsImages)
    
    defOutputExtension = "JPG" 'sReadINI("Output", "Ext", defCommonSettingsImages)
    defJpegQuality = checkNumeric(sReadINI("Output", "JPGQuality", defCommonSettingsImages))
    
    If defJpegQuality = 0 Then defJpegQuality = 100
    
    defMainImageXRatio = checkNumeric(sReadINI("Output", "MainXRatio", defCommonSettingsImages))
    If defMainImageXRatio = 0 Then defMainImageXRatio = 210
    defMainImageYRatio = checkNumeric(sReadINI("Output", "MainYRatio", defCommonSettingsImages))
    If defMainImageYRatio = 0 Then defMainImageYRatio = 158
    defMainImageWidth = checkNumeric(sReadINI("Output", "MainWidth", defCommonSettingsImages))
    If defMainImageWidth = 0 Then defMainImageWidth = 210
    defMainImageHeight = checkNumeric(sReadINI("Output", "MainHeight", defCommonSettingsImages))
    If defMainImageHeight = 0 Then defMainImageHeight = 158
    
    defThumbnailImageXRatio = checkNumeric(sReadINI("Output", "ThumbXRatio", defCommonSettingsImages))
    If defThumbnailImageXRatio = 0 Then defThumbnailImageXRatio = 78
    defThumbnailImageYRatio = checkNumeric(sReadINI("Output", "ThumbYRatio", defCommonSettingsImages))
    If defThumbnailImageYRatio = 0 Then defThumbnailImageYRatio = 70
    defThumbnailImageWidth = checkNumeric(sReadINI("Output", "ThumbWidth", defCommonSettingsImages))
    If defThumbnailImageWidth = 0 Then defThumbnailImageWidth = 78
    defThumbnailImageHeight = checkNumeric(sReadINI("Output", "ThumbHeight", defCommonSettingsImages))
    If defThumbnailImageHeight = 0 Then defThumbnailImageHeight = 70
    
    
    
   
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Images readINIImages: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub readIniNewMedia(targetradio As String, caller As Form)
On Error GoTo ErrorHandler

    defFTPHost = sReadINI(targetradio, "host", defCommonSettingsNewMedia)
    defFTPUserName = sReadINI(targetradio, "username", defCommonSettingsNewMedia)
    defFTPPassword = sReadINI(targetradio, "password", defCommonSettingsNewMedia)
    
    defLocalNewsListFile = defCommonPath & "\news\news_" & targetradio & ".xml"
    defRemoteNewsListFile = sReadINI(targetradio, "remoteNewsXML", defCommonSettingsNewMedia)
    
    defRemoteNewsThumbnailImagesPath = sReadINI(targetradio, "NewsThumbImagesPath", defCommonSettingsNewMedia)
    defRemoteNewsMainImagesPath = sReadINI(targetradio, "NewsImagesPath", defCommonSettingsNewMedia)
    
    defFTPNewsEnabled = checkNumeric(sReadINI(targetradio, "IsEnabled", defCommonSettingsNewMedia))
    
    defFTPNewsLast = checkNumeric(sReadINI(targetradio, "NewsLast", defCommonSettingsNewMedia))
    
    With caller
        .txtFtpHost.text = defFTPHost
        .txtFtpUser.text = defFTPUserName
        .txtFtpPassword.text = defFTPPassword
    
        .txtXmlNewsLocal.text = defLocalNewsListFile
        .txtXmlNewsRemote.text = defRemoteNewsListFile
    
        .txtNewsMainImagesPath.text = defRemoteNewsMainImagesPath
        .txtNewsThumbnailImagesPath.text = defRemoteNewsThumbnailImagesPath
    
        Call setCheckBoxValue(.chkFtpNewsEnabled, defFTPNewsEnabled)
    
        If defFTPNewsLast > 0 Then
            Call SelectItemData(.cboNewsLast, CLng(defFTPNewsLast))
        Else
            Call SelectItemData(.cboNewsLast, 7)
        End If
        
        .btnEditRemoteSettings.Enabled = True
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readIniNewMedia: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub readIniThisRadioNewMedia(targetradio As String)
On Error GoTo ErrorHandler


    defFTPHost = sReadINI(targetradio, "host", defCommonSettingsNewMedia)
    defFTPUserName = sReadINI(targetradio, "username", defCommonSettingsNewMedia)
    defFTPPassword = sReadINI(targetradio, "password", defCommonSettingsNewMedia)
    
    defLocalNewsListFile = defCommonPath & "\news\news_" & targetradio & ".xml"
    defRemoteNewsListFile = sReadINI(targetradio, "remoteNewsXML", defCommonSettingsNewMedia)
    
    defRemoteNewsThumbnailImagesPath = sReadINI(targetradio, "NewsThumbImagesPath", defCommonSettingsNewMedia)
    defRemoteNewsMainImagesPath = sReadINI(targetradio, "NewsImagesPath", defCommonSettingsNewMedia)
    
    defFTPNewsEnabled = checkNumeric(sReadINI(targetradio, "IsEnabled", defCommonSettingsNewMedia))
    
    defFTPNewsLast = checkNumeric(sReadINI(targetradio, "NewsLast", defCommonSettingsNewMedia))
    
    If defFTPNewsLast = 0 Then defFTPNewsLast = 7

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readIniThisRadioNewMedia: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub readINIAds()
On Error GoTo ErrorHandler

    ' selected CLX group
    defSelectedAdCLXGroup = sReadINI("CLX", "Group", INIFileNameAds)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Ads readINIAds: " & Err.Number & "  " & Err.Description)
End Sub

