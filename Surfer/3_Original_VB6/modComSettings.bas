Attribute VB_Name = "modComSettings"
Option Explicit: DefObj A-Z

'Added for sync commands
Public prevExchangeFile As String

Public defApplicationData_Common As String
Public defDocumentsData_Common As String

Public defCommonSettingsPath As String
Public defApplicationSettingsPath As String

Public defLocalSettingsPath As String  '"C:\42Player\initial\42Player.ini" and stations
Public defLocalTMPPath As String
Public defLocalLogPath As String
Public defLocalDataPath As String   ' used by now only in mirror

Public defLocalDocumentsPath As String      'c:\documents and settings\all users\documents

Public defErrorLogPath As String

Private Const CSIDL_COMMON_APPDATA = &H23
Private Const CSIDL_COMMON_DOCUMENTS = &H2E



 '### Declarations - place this part in the Declarations section of a code file (at the very top of the code)
Public Enum eSpecialFolders
  SpecialFolder_AppData = &H1A        'for the current Windows user, on any computer on the network [Windows 98 or later]
  SpecialFolder_CommonAppData = &H23  'for all Windows users on this computer [Windows 2000 or later]
  SpecialFolder_LocalAppData = &H1C   'for the current Windows user, on this computer only [Windows 2000 or later]
  SpecialFolder_Documents = &H5       'the Documents folder for the current Windows user
  SpecialFolder_DocumentsAllUsers = &H2E 'the Documents folder for all users
End Enum

Private Declare Function SHGetFolderPath _
                        Lib "shfolder.dll" Alias "SHGetFolderPathA" _
                        (ByVal hwndOwner As Long, _
                         ByVal nFolder As Long, _
                         ByVal hToken As Long, _
                         ByVal dwReserved As Long, _
                         ByVal lpszPath As String) As Long


  '### The routine - place this part before/after any other rotuine
Public Function SpecialFolder(pFolder As eSpecialFolders) As String
'Returns the path to the specified special folder (AppData etc)

Dim objShell  As Object
Dim objFolder As Object

  Set objShell = CreateObject("Shell.Application")
  Set objFolder = objShell.namespace(CLng(pFolder))

  If (Not objFolder Is Nothing) Then SpecialFolder = objFolder.Self.Path

  Set objFolder = Nothing
  Set objShell = Nothing

  If SpecialFolder = "" Then Err.Raise 513, "SpecialFolder", "The folder path could not be detected"

End Function

Public Function strGetCommonAppDataPath() As String
    Dim strPath As String

    strPath = Space$(512)
    Call SHGetFolderPath(0, CSIDL_COMMON_APPDATA, 0, 0, strPath)
    strPath = Left$(strPath, InStr(strPath, vbNullChar))

    strGetCommonAppDataPath = Trim$(strPath)
End Function

Public Function strGetCommonDocumentsPath() As String
    Dim strPath As String

    strPath = Space$(512)
    Call SHGetFolderPath(0, CSIDL_COMMON_DOCUMENTS, 0, 0, strPath)
    strPath = Left$(strPath, InStr(strPath, vbNullChar))

    strGetCommonDocumentsPath = Trim$(strPath)
End Function

'**************************************************************************************************
'**************************************************************************************************
'*** LOCAL SETTINGS (42Player.ini)
'**************************************************************************************************
'**************************************************************************************************
Public Sub checkAndCreateLocalSettings(thisApp As String)
On Error GoTo ErrorHandler
    
    Dim oldFile As String
    Dim oldAppPath As String
    
    defApplicationData_Common = strGetCommonAppDataPath & "\42net\" 'SpecialFolder(SpecialFolder_CommonAppData) & "\42net\"
    defDocumentsData_Common = strGetCommonDocumentsPath & "\42net\" 'SpecialFolder(SpecialFolder_DocumentsAllUsers) & "\42net\"
    defApplicationData_Common = Replace$(defApplicationData_Common, vbNullChar, "")
    defDocumentsData_Common = Replace$(defDocumentsData_Common, vbNullChar, "")
    
    defLocalSettingsPath = defApplicationData_Common & "localsettings\"
    Call MakeSureDirectoryPathExists(defLocalSettingsPath)
    
    defLocalTMPPath = defApplicationData_Common & "data-tmp\"
    MakeSureDirectoryPathExists defLocalTMPPath
    
    defLocalDocumentsPath = defDocumentsData_Common & thisApp & "\"
    Call MakeSureDirectoryPathExists(defLocalDocumentsPath)
    
    defLocalLogPath = defApplicationData_Common & "log\" & thisApp & "\"
    Call MakeSureDirectoryPathExists(defLocalLogPath)
    
    defLocalDataPath = defApplicationData_Common & "data\"
    Call MakeSureDirectoryPathExists(defLocalDataPath)
    
    
    defErrorLogPath = defApplicationData_Common & "error\" & thisApp & "\"
    Call MakeSureDirectoryPathExists(defErrorLogPath)
    
    INIFileNameCommon = defLocalSettingsPath & "42Player.ini"
    
    ' if not found, obviously is on old space (C:\42Player\initial\"
    If sFileExist(INIFileNameCommon) = False Then
        oldFile = "C:\42Player\initial\42Player.ini"
        If sFileExist(oldFile) = True Then
            Call moveOldFileToLocalSettings(oldFile, INIFileNameCommon)
            oldAppPath = LCase(sReadINI("App", "Path", INIFileNameCommon))
            If oldAppPath = "c:\42net" Or oldAppPath = "c:\42net\" Then
                Call sWriteINI2("App", "Path", "c:\program files\42net\", INIFileNameCommon)
            End If
        Else
            ' not found
            Call MsgBox("Can't find main system file!" & vbNewLine & "Please contact system administrator!", vbCritical, "")
            End
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "checkAndCreateLocalSettings: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub moveOldFileToLocalSettings(ByVal sourceFile As String, ByVal targetFile As String)
On Error GoTo ErrorHandler
    
    Dim fso
    
    If sFileExist(targetFile) = False Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        fso.MoveFile sourceFile, targetFile
    
        Set fso = Nothing
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "moveOldFileToLocalSettings: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

' allways called after "readIniStartup"
Public Function checkApplicationPath(toContinue As Boolean) As Boolean
On Error GoTo ErrorHandler
    
    Dim errString1 As String
    Dim errString2 As String
    
    If DirExists(defApplicationPath) = False Then
        errString1 = sysCaptions_common_warning(16) & vbNewLine & "Please contact system administrator!" & vbNewLine & defApplicationPath
    End If
    
    If DirExists(defCommonPath) = False Then
        errString2 = sysCaptions_common_warning(17) & vbNewLine & "Please contact system administrator!" & vbNewLine & defCommonPath
    End If
    
    'MsgBox defApplicationPath & " " & DirExists(defApplicationPath) & vbNewLine & defCommonPath & " " & DirExists(defCommonPath)
     
    If Len(errString1 & errString2) = 0 Then
        checkApplicationPath = True
    Else
        If toContinue = False Then
            Call MsgBox(errString1 & vbNewLine & errString2, vbCritical, defApplicationName)
            End
        End If
        checkApplicationPath = False
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "checkApplicationPath: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

'**************************************************************************************************
'**************************************************************************************************
'*** SETTINGS
'**************************************************************************************************
'**************************************************************************************************
Public Sub checkAndCreateSettings(computerName As String, thisApplicationIs As String)
On Error GoTo ErrorHandler
    
    defCommonSettingsPath = defCommonPath & "settings\"
    defApplicationSettingsPath = defCommonPath & "settings\" & computerName & "\"
    
    If DirExists(defApplicationSettingsPath) = False Then
        Call MakeSureDirectoryPathExists(defApplicationSettingsPath)
    End If
    
    If Len(thisApplicationIs) > 0 Then
        Call moveSettingsFileFromLocalToServer(thisApplicationIs, defApplicationSettingsPath)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "checkAndCreateSettings: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub moveSettingsFileFromLocalToServer(applicationIS As String, settingsPathOnServer As String)
On Error GoTo ErrorHandler
    
    Dim fso
    Dim settingsFile As String
    Dim sourceFile As String
    Dim targetFile As String
   
    Select Case applicationIS
        Case "admintools"
            settingsFile = "42AdminTools.ini"
        Case "news"
            settingsFile = "42News.ini"
        Case "copyvoice"
            settingsFile = "42Encoder.ini"
        Case "switchout"
            settingsFile = "42SwitchOut.ini"
        Case "commercials"
            settingsFile = "42Ads.ini"
       Case "multiplayer"
            settingsFile = "42Multi.ini"
        Case "newmedia"
            settingsFile = "42NewMedia.ini"
        Case "playlisteditor"
            settingsFile = "42Editor.ini"
        Case "receditor"
            settingsFile = "42Recorder.ini"
        Case "reporter"
            settingsFile = "42Reporter.ini"
        Case "simpleclx"
            settingsFile = "42simpledispo.ini"
        Case "stationcheck"
            settingsFile = "42StationCheck.ini"
        Case "streamcastermc"
            settingsFile = "42StreamCaster.ini"
        Case "surfer"
            settingsFile = "42Surfer.ini"
        Case "uploadimages"
            settingsFile = "42Images.ini"
        Case "selector"
            settingsFile = "42selector.ini"
        Case "importdatabase"
            settingsFile = "42import.ini"   ' nau
        Case "importdatabase2"
            settingsFile = "42import2.ini"   'dcm
        Case "cartswall"
            settingsFile = "42CartsWall.ini"   'dcm
    End Select
    
    sourceFile = "C:\42Player\initial\" & settingsFile
    targetFile = settingsPathOnServer & settingsFile
    
    If sFileExist(targetFile) = False Then
        If sFileExist(sourceFile) = True Then
            Set fso = CreateObject("Scripting.FileSystemObject")
            fso.MoveFile sourceFile, targetFile
        End If
    End If
     
    INIFileNameThisApp = targetFile
      
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "moveSettingsFileFromLocalToServer: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub initAppSettingsOnComputer(drlBox As DirListBox, cbo As ComboBox, whichApp As String)
On Error GoTo ErrorHandler
    
    Dim selInitialFile As String
    Dim selAppDirectory As String
    Dim i As Integer
    
    cbo.Clear
    
    With drlBox
        .Path = defCommonSettingsPath
        
        For i = 0 To .ListCount - 1
            selAppDirectory = .List(i)
            cbo.AddItem Replace$(selAppDirectory, defCommonSettingsPath, "")
        Next i
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "initAppSettingsOnComputer: " & Err.Number & "  " & Err.Description & "  " & Erl & " caller: " & whichApp)
End Sub

