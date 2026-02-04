Attribute VB_Name = "modComSettings_Player"
Option Explicit

Public Sub checkStationSettings(stationNR As Integer)
On Error GoTo ErrorHandler
    
    Dim oldFile As String
    Dim oldAppPath As String
    Dim checkIniFile As String
    
    Select Case stationNR
        Case 1
            INIFileName = defLocalSettingsPath & "42Player_station1.ini"
            oldFile = "C:\42Player\initial\42Player_station1.ini"
        Case 2
            INIFileName = defLocalSettingsPath & "42Player_station2.ini"
            oldFile = "C:\42Player\initial\42Player_station2.ini"
        Case 3
            INIFileName = defLocalSettingsPath & "42Player_station3.ini"
            oldFile = "C:\42Player\initial\42Player_station3.ini"
        Case 4
            INIFileName = defLocalSettingsPath & "42Player_station4.ini"
            oldFile = "C:\42Player\initial\42Player_station4.ini"
    End Select

        
    ' if not found, obviously is on old space (C:\42Player\initial\"
    If sFileExist(INIFileName) = False Then
        If sFileExist(oldFile) = True Then
            Call moveOldFileToLocalSettings(oldFile, INIFileName)
        Else
            If sFileExist(INIFileNameCommon) = True Then
                Call copyDuplicateFromFirstIni(INIFileNameCommon, INIFileName)
            Else
                Call ErrorLogWrite("", INIFileName & " missing, can't create copy even from main " & INIFileNameCommon)
            End If
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "checkStationSettings: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub copyDuplicateFromFirstIni(sourceFile As String, targetFile As String)
On Error GoTo ErrorHandler
    
    Dim fso
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.MoveFile sourceFile, targetFile
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "copyDuplicateFromFirstIni: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

