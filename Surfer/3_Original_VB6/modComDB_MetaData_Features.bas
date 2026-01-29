Attribute VB_Name = "modComDB_MetaData_Features"
Option Explicit

Public Function makeSimpleFile(ByVal inFileName As String) As String
On Error GoTo ErrorHandler
    
    Dim outFileName As String
    
    outFileName = clearHunText(inFileName)
    outFileName = Replace$(outFileName, ":", "")
    outFileName = Replace$(outFileName, "'", "")
    outFileName = Replace$(outFileName, "/", "")
    outFileName = Replace$(outFileName, "--", "-")
    outFileName = Replace$(outFileName, ".", "")
    outFileName = Replace$(outFileName, ",", "")
    outFileName = Replace$(outFileName, "+", " ")
    outFileName = Replace$(outFileName, ";", "")
    outFileName = Replace$(outFileName, "!", "")
    outFileName = Replace$(outFileName, "?", "")
    outFileName = Replace$(outFileName, "&", "_")
    
    makeSimpleFile = Trim(outFileName)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "makeSimpleFile " & Err.Number & "  " & Err.Description)
End Function

Public Sub exportThisSound(ByVal sourceFile As String, ByVal selTitle As String)
On Error GoTo ErrorHandler

    Dim saveFile As String
    Dim thisExtension As String
    
     thisExtension = GetSoundExtension(sourceFile)
     
     saveFile = makeSimpleFile(Trim$(selTitle))
      
      If Len(saveFile) = 0 Then saveFile = "export-" & Format(Now, "yyMMdd_HHmmss")
      
      With frm42MetaData.dlgMetaData
          .CancelError = True
          .flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
          '.Filter = sysCaptions_common_dialog(6) & " (*.*)|*.*|RTF (*.mp1)|*.rtf|Szövegfájlok(*.txt)|*.txt"
          .DialogTitle = sysCaptions_common_dialog(11) '"Hanganyag exportálása"
          .InitDir = defSoundExportPath
          .FileName = saveFile 'makeSimpleFile(saveFile)
          
          .ShowSave
          
          defSoundExportPath = ExtractPath(.FileName) & "\"
        
          saveFile = .FileName
      
          Call sWriteINI2("Export", "Path", defSoundExportPath, INIFileNameThisApp)
      End With
    
     DoEvents
     
     With frm42MetaData
          
        .fraMetadataProgressbar.Visible = True
        .ZOrder 0
        Call CopyFast(sourceFile, saveFile & "." & thisExtension, .pgbMetadata)
        
        .fraMetadataProgressbar.Visible = False
    End With
    
Exit Sub
ErrorHandler:
    Select Case Err
        Case 32755 '  Dialog Cancelled
    Case Else
        Call ErrorLogWrite("ERR", "exportThisSound: " & Err.Number & "  " & Err.Description & " " & Erl)
    End Select
End Sub

Public Sub setPerformerPic(performerPic As String, toolTip As String)
On Error GoTo ErrorHandler
    
    If sFileExist(performerPic) = False Then
        If metaDataFlagIs = "D" Then
            MsgBox "Az elõadói kép nem található: " & toolTip
        Else
            MsgBox "A voice kép nem található: " & toolTip
        End If
        Exit Sub
    End If
    
    With frm42MetaData.pctPicture(0)
        Set .Picture = LoadPicture(performerPic)
        .ScaleMode = 3
        .AutoRedraw = True
        .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight, 0, 0, .Picture.Width / 26.46, .Picture.Height / 26.46
        .ToolTipText = toolTip
        .AutoRedraw = False
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPerformerPic: " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub setSongPic(songPic As String, toolTip As String)
10    On Error GoTo ErrorHandler
           
20        If sFileExist(songPic) = False Then
30            MsgBox "Az dal képe nem található: " & toolTip
40            Exit Sub
50        End If
          
60        With frm42MetaData.pctPicture(1)
70            Set .Picture = LoadPicture(songPic)
80            .ScaleMode = 3
90            .AutoRedraw = True
100           .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight, 0, 0, .Picture.Width / 26.46, .Picture.Height / 26.46
110           .ToolTipText = toolTip
120           .AutoRedraw = False
130       End With

140   Exit Sub
ErrorHandler:
150       Call ErrorLogWrite("ERR", "setSongPic: " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub setThisSongWebPicture(songID As Long, performerID As Long)
On Error GoTo ErrorHandler
    
    Dim songImageFile As String
    Dim performerImageFile As String
    
    songImageFile = defSongPicturePath & get42SoundPath("S", songID) & ".jpg"
    performerImageFile = defArtistPicturePath & get42SoundPath("P", performerID) & ".jpg"
    
    With frm42MetaData
        If sFileExist(songImageFile) = True Then
            .lblPicture(1).Visible = False
            Call setSongPic(songImageFile, "S" & Format(songID, "0000000") & ".jpg")
            '.cmdDownloadPicture(1).Visible = True
        Else
            .lblPicture(1).Visible = True
            Set .pctPicture(1).Picture = LoadPicture()
            '.cmdDownloadPicture(1).Visible = False
        End If
        
        If sFileExist(performerImageFile) Then
            .lblPicture(0).Visible = False
            Call setPerformerPic(performerImageFile, "P" & Format(performerID, "0000000") & ".jpg")
            '.cmdDownloadPicture(0).Visible = True
        Else
            .lblPicture(0).Visible = True
            Set .pctPicture(0).Picture = LoadPicture()
            '.cmdDownloadPicture(0).Visible = False
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setThisSongWebPicture: " & Err.Number & " " & Erl)
End Sub

Public Sub setThisVoiceWebPicture(voiceID As Long)
On Error GoTo ErrorHandler
    
    Dim voiceImageFile As String
    
    voiceImageFile = defVoicePicturePath & get42SoundPath("V", voiceID) & ".jpg"
    
    With frm42MetaData
        If sFileExist(voiceImageFile) = True Then
            .lblPicture(0).Visible = False
            Call setSongPic(voiceImageFile, "V" & Format(voiceID, "0000000") & ".jpg")
        Else
            .lblPicture(0).Visible = True
            Set .pctPicture(0).Picture = LoadPicture()
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setThisVoiceWebPicture: " & Err.Number & " " & Erl)
End Sub
