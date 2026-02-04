Attribute VB_Name = "modComDB_MetaData_Archiving_Selecting"
Option Explicit


Public deleteDataFlagIs As String
Public deleteDataID As Long
Public deleteDataTitle As String
Public deleteDataTableIs As String
Public deleteDataModeIs As String

Public trashDataID As Long
Public trashDataTitle As String


'********************************************************************************************************
'********************************************************************************************************
'*** SONGS
'********************************************************************************************************
'********************************************************************************************************


'********************************************************************************************************
'********************************************************************************************************
'*** MOVE
'********************************************************************************************************
'********************************************************************************************************
Public Sub moveThisOrSelectedSoundToSoundGroup(ByVal selForm As Form, ByVal grid As MSHFlexGrid, _
                                              ByVal soundID As Long, ByVal selTable As String, ByVal selIDField As String, ByVal selGroupField As String, newSoundGroup As Long, _
                                              IDCol As Integer, titleCol As Integer, markSelectionCol As Integer, _
                                              selectedCtrl As Long, selectedFrom As Long, selectedTo As Long, moveMode As String)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim thisID As Long
    Dim selectedVoiceIsBetweenGroup As Boolean
    
    With selForm
        .fraMainProgressbar.Visible = True
        .fraMainProgressbar.ZOrder 0
    End With
    
    If (selectedFrom = 0 Or selectedTo = 0) And selectedCtrl = 0 Then
        soundMoveToAnotherSoundGroup soundID, selTable, selIDField, selGroupField, newSoundGroup, moveMode '"Surfer Browser: áthelyezés"
    Else
        With grid 'frm42SoundBrowser.flxVoices
            .Redraw = False
            For lRow = 1 To .Rows - 1
                If .TextMatrix(lRow, markSelectionCol) = "X" Then
                    selForm.asxMainProgressbar.Caption = .TextMatrix(lRow, titleCol)
                    DoEvents
                    thisID = checkLongNumeric(.TextMatrix(lRow, IDCol))
                    soundMoveToAnotherSoundGroup thisID, selTable, selIDField, selGroupField, newSoundGroup, moveMode '"Surfer Browser: csoportos áthelyezés"
                    If thisID = soundID Then selectedVoiceIsBetweenGroup = True
                End If
            Next lRow
            .Redraw = True
        End With
        
        'if selected dragndropped is not between multi selection then force move that voice too
        If selectedVoiceIsBetweenGroup = False Then soundMoveToAnotherSoundGroup soundID, selTable, selIDField, selGroupField, newSoundGroup, moveMode '"Surfer SoundBrowser: csoportos áthelyezés"
    End If
    
    selForm.fraMainProgressbar.Visible = False
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "moveThisOrSelectedSoundToSoundGroup: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

'********************************************************************************************************
'********************************************************************************************************
'*** COPY
'********************************************************************************************************
'********************************************************************************************************

Public Sub copyThisOrSelectedSoundToSoundGroup(ByVal selForm As Form, ByVal grid As MSHFlexGrid, _
                                                ByVal soundID As Long, ByVal selFlag As String, _
                                                ByVal selTable As String, ByVal selIDField As String, ByVal selGroupField As String, ByVal newSoundGroup As Long, _
                                                IDCol As Integer, titleCol As Integer, markSelectionCol As Integer, _
                                                selectedCtrl As Long, selectedFrom As Long, selectedTo As Long, copyMode As String)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim thisID As Long
    Dim selectedVoiceIsBetweenGroup As Boolean
    
    Dim newID As Long
    Dim newSoundID As Long
    Dim thisSourceFile As String
    Dim thisTargetFile As String
   
    With selForm
        .fraMainProgressbar.Visible = True
        .fraMainProgressbar.ZOrder 0
    
        If (selectedFrom = 0 Or selectedTo = 0) And selectedCtrl = 0 Then
            .asxMainProgressbar.Caption = ""
            
            newID = cloneOrCopyToAnotherTable_AnyTable(selFlag, selTable, selTable, selIDField, selIDField, soundID, "clone")
            
            If selFlag = "D" Then
                newSoundID = getNextSongID

                executeQuery_SQL "songs", "UPDATE " & defTblSong & " SET " & def_00_DataID & " = " & newSoundID & " WHERE " & def_00_ID & " = " & newID
                soundMoveToAnotherSoundGroup newSoundID, selTable, selIDField, selGroupField, newSoundGroup, copyMode '"Surfer Browser: áthelyezés"
            Else
                soundMoveToAnotherSoundGroup newID, selTable, selIDField, selGroupField, newSoundGroup, copyMode '"Surfer Browser: áthelyezés"

                newSoundID = newID
            End If
            
            thisSourceFile = GetTotalPath(selFlag, soundID)
            thisTargetFile = GetTotalPath(selFlag, newSoundID)
            CopyFast thisSourceFile, thisTargetFile, selForm.pgbMainProgressBar
        Else
            With grid
                .Redraw = False
                For lRow = 1 To .Rows - 1
                    If .TextMatrix(lRow, markSelectionCol) = "X" Then
                        selForm.asxMainProgressbar.Caption = .TextMatrix(lRow, titleCol)
                        DoEvents
                        thisID = checkLongNumeric(.TextMatrix(lRow, IDCol))
                        newID = cloneOrCopyToAnotherTable_AnyTable(selFlag, selTable, selTable, selIDField, selIDField, thisID, "clone")
                          
                        If selFlag = "D" Then
                            newSoundID = getNextSongID

                            executeQuery_SQL "songs", "UPDATE " & defTblSong & " SET " & def_00_DataID & " = " & newSoundID & " WHERE " & def_00_ID & " = " & newID
                            soundMoveToAnotherSoundGroup newSoundID, selTable, selIDField, selGroupField, newSoundGroup, copyMode '"Surfer Browser: csop. áthelyezés"
                        Else
                            soundMoveToAnotherSoundGroup newID, selTable, selIDField, selGroupField, newSoundGroup, copyMode '"Surfer Browser: csop. áthelyezés"
                            newSoundID = newID
                        End If
            
                        thisSourceFile = GetTotalPath(selFlag, thisID)
                        
                        thisTargetFile = GetTotalPath(selFlag, newSoundID)
                        
                        CopyFast thisSourceFile, thisTargetFile, selForm.pgbMainProgressBar
                        If thisID = soundID Then selectedVoiceIsBetweenGroup = True
                    End If
                Next lRow
                .Redraw = True
            End With
            
            'if selected dragndropped is not between multi selection then force move that voice too
            If selectedVoiceIsBetweenGroup = False Then
              
                .asxMainProgressbar.Caption = ""
                thisID = soundID
                newID = cloneOrCopyToAnotherTable_AnyTable(selFlag, selTable, selTable, selIDField, selIDField, thisID, "clone")

                If selFlag = "D" Then
                    newSoundID = getNextSongID
                    
                    executeQuery_SQL "songs", "UPDATE " & defTblSong & " SET " & def_00_DataID & " = " & newSoundID & " WHERE " & def_00_ID & " = " & newID
                    soundMoveToAnotherSoundGroup newSoundID, selTable, selIDField, selGroupField, newSoundGroup, copyMode
                Else
                    soundMoveToAnotherSoundGroup newID, selTable, selIDField, selGroupField, newSoundGroup, copyMode '"Surfer Browser: csop. áthelyezés"
                    newSoundID = newID
                End If

                thisSourceFile = GetTotalPath(selFlag, soundID)
                thisTargetFile = GetTotalPath(selFlag, newSoundID)
                CopyFast thisSourceFile, thisTargetFile, selForm.pgbMainProgressBar
            End If
        End If
        
        .fraMainProgressbar.Visible = False
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "copyThisOrSelectedSoundToSoundGroup: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub soundMoveToAnotherSoundGroup(ByVal soundID As Long, ByVal selTable As String, ByVal selIDField As String, ByVal selGroupField As String, ByVal newGroupID As Long, ByVal v_03_RecordModifyMode As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Exit Sub
    End If
    
    query = "UPDATE " & selTable & " SET "
    
    If selTable <> defTblCLXCompositions Then
        query = query & def_03_RecordModifyDate & " = " & NormalToUnix(Now, "soundMoveToAnotherSoundGroup") & ", "
        query = query & def_03_RecordModifyComputer & " = '" & setDatabaseTextFieldNews(defComputerName, 0) & "', "
        query = query & def_03_RecordModifyMode & " = '" & setDatabaseTextFieldNews(v_03_RecordModifyMode, 40) & "', "
        query = query & def_03_RecordModifyUser & " = " & currentUserID & ", "
    End If
    query = query & selGroupField & " = " & newGroupID
    query = query & " where " & selIDField & " = " & soundID
    
    Select Case selTable
        Case defTblCLXCompositions
            executeQuery_SQL "structure", query
        Case Else
            executeQuery_SQL "songs", query
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("recorder", "soundMoveToAnotherSoundGroup: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub deleteThisOrSelectedCLX(ByVal directionIs As String, ByVal deleteMode As String, _
                                   ByVal grid As MSHFlexGrid, ByVal soundID As Long, _
                                     selCtrl As Long, selFrom As Long, selTo As Long, _
                                     displayLabel As asxPanel, pgb As ccrpProgressBar, _
                                     isSelectedColumn As Integer)
On Error GoTo ErrorHandler
    
    Dim thisID As Long
    Dim insertText As String
    Dim query As String
    Dim lRow As Long
    Dim selectedVoiceIsBetweenGroup As Boolean
    
    Select Case directionIs
        Case "totrash"
            insertText = "del|" & NormalToUnix(Now, "deleteThisOrSelectedCLX") & "|" & currentUserID & "|" & deleteMode
            query = "UPDATE " & defTblCLXCompositions & " SET " & defCLXCompCode & " = '" & Left$(insertText, 39) & "'"
        Case "restoreback"
            query = "UPDATE " & defTblCLXCompositions & " SET " & defCLXCompCode & " = ' '"
        Case "finaldelete"
            query = "DELETE FROM " & defTblCLXCompositions
    End Select
        
    If (selFrom = 0 Or selTo = 0) And selCtrl = 0 Then
        thisID = soundID
        executeQuery_SQL "structure", query & " WHERE " & defCLXCompID & " = " & thisID
    Else
        With grid
            '.Redraw = True
            .Redraw = False
            With pgb
                .min = 0
                .value = 0
                .max = grid.Rows
            End With
            
            For lRow = 1 To .Rows - 1
                
                If .TextMatrix(lRow, isSelectedColumn) = "X" Then
                    
                    displayLabel.Caption = .TextMatrix(lRow, 2)
                    pgb.value = lRow
                    DoEvents
                    
                    thisID = checkLongNumeric(.TextMatrix(lRow, 0))
                    executeQuery_SQL "structure", query & " WHERE " & defCLXCompID & " = " & thisID
                    
                    If thisID = soundID Then selectedVoiceIsBetweenGroup = True
                End If
            Next lRow
            .Redraw = True
        End With
        
        If selectedVoiceIsBetweenGroup = False Then
            thisID = soundID
            executeQuery_SQL "structure", query & " WHERE " & defCLXCompID & " = " & thisID
        End If
    End If
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("recorder", "deleteThisOrSelectedCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub deleteThisOrSelectedSound(ByVal directionIs As String, ByVal deleteMode As String, ByVal selFlag As String, ByVal grid As MSHFlexGrid, _
                                    ByVal soundID As Long, IDCol As Integer, markSelectionCol As Integer, _
                                     selCtrl As Long, selFrom As Long, selTo As Long, _
                                     displayLabel As asxPanel, pgb As ccrpProgressBar)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim thisID As Long
    Dim selectedVoiceIsBetweenGroup As Boolean
    
    Dim thisSourceDir As String
    Dim thisTargetDir As String
    
    
    Dim thisSourceFile As String
    Dim thisTargetFile As String
    
    
    Dim thisSourceTable As String
    Dim thisTargetTable As String
    
    Dim thisSourceIDField As String
    Dim thisTargetIDField As String
    
    'MsgBox directionIs
    
    'AdminWrite "selFrom: " & selFrom & " selTo: " & selTo & " selCtrl: " & selCtrl
    
    'debug.print "deleteThisOrSelectedSound: " &
    
    Select Case directionIs
        Case "totrash"
            thisSourceDir = getSoundPathByFlag(selFlag)
            thisTargetDir = getArchivingPathByFlag(selFlag)
             
            Select Case selFlag
                Case "D"
                    thisSourceTable = defTblSong
                    thisTargetTable = defTblSong_Archive
                    
                    thisSourceIDField = def_00_DataID
                    thisTargetIDField = def_00_DataID
                Case "S"
                    thisSourceTable = defTblJingle
                    thisTargetTable = defTblJingle_Archive
                    
                    thisSourceIDField = def_00_ID
                    thisTargetIDField = def_00_ID_arch
                Case "V"
                    thisSourceTable = defTblVoice
                    thisTargetTable = defTblVoice_Archive
                    
                    thisSourceIDField = def_00_ID
                    thisTargetIDField = def_00_ID_arch
            End Select
        
        Case "restoreback", "finaldelete"
            thisSourceDir = getArchivingPathByFlag(selFlag)
            thisTargetDir = getSoundPathByFlag(selFlag)
            
            Select Case selFlag
                Case "D"
                    thisSourceTable = defTblSong_Archive
                    thisTargetTable = defTblSong
                    
                    thisSourceIDField = def_00_DataID
                    thisTargetIDField = def_00_DataID
                Case "S"
                    thisSourceTable = defTblJingle_Archive
                    thisTargetTable = defTblJingle
                    
                    thisSourceIDField = def_00_ID_arch
                    thisTargetIDField = def_00_ID
                Case "V"
                    thisSourceTable = defTblVoice_Archive
                    thisTargetTable = defTblVoice
                    
                    thisSourceIDField = def_00_ID_arch
                    thisTargetIDField = def_00_ID
            End Select
            
            If directionIs = "restoreback" And selFlag <> "D" Then executeQuery_SQL "songs", "set identity_insert " & thisTargetTable & " on"
    End Select
    
    thisSourceDir = Trim$(thisSourceDir)
    If Right$(thisSourceDir, 1) <> "\" Then thisSourceDir = thisSourceDir & "\"
    
    thisTargetDir = Trim$(thisTargetDir)
    If Right$(thisTargetDir, 1) <> "\" Then thisTargetDir = thisTargetDir & "\"
    
    If (selFrom = 0 Or selTo = 0) And selCtrl = 0 Then
        thisSourceFile = thisSourceDir & get42SoundPath(selFlag, soundID) & ".rad"
        thisTargetFile = thisTargetDir & get42SoundPath(selFlag, soundID) & ".rad"
        
        If directionIs <> "finaldelete" Then
            If sFileExist(thisSourceFile) = True Then Call moveFile("archive_Voices", thisSourceFile, thisTargetFile)
            
            cloneOrCopyToAnotherTable_AnyTable selFlag, thisSourceTable, thisTargetTable, thisSourceIDField, thisTargetIDField, soundID, "move"
            'voiceUpdateVoiceDatabase soundID, "", -1, deleteMode
            updateSelectedDatabase selFlag, thisTargetTable, thisTargetIDField, soundID, "", -1, deleteMode
            
        Else
            executeQuery_SQL "songs", "UPDATE " & thisSourceTable & " SET valid = 0 WHERE " & thisSourceIDField & " = " & soundID
            deleteThisFile thisSourceFile
        End If
    Else
        With grid
            '.Redraw = True
            .Redraw = False
            With pgb
                .min = 0
                .value = 0
                .max = grid.Rows
            End With
            
            For lRow = 1 To .Rows - 1
                
                If .TextMatrix(lRow, markSelectionCol) = "X" Then
                    
                    displayLabel.Caption = .TextMatrix(lRow, 2)
                    pgb.value = lRow
                    DoEvents
                    thisID = checkLongNumeric(.TextMatrix(lRow, IDCol))
                    thisSourceFile = thisSourceDir & get42SoundPath(selFlag, thisID) & ".rad"
                    thisTargetFile = thisTargetDir & get42SoundPath(selFlag, thisID) & ".rad"

                    If directionIs <> "finaldelete" Then
                        If sFileExist(thisSourceFile) = True Then Call moveFile("archive_Voices", thisSourceFile, thisTargetFile)
                        cloneOrCopyToAnotherTable_AnyTable selFlag, thisSourceTable, thisTargetTable, thisSourceIDField, thisTargetIDField, thisID, "move"
                        updateSelectedDatabase selFlag, thisTargetTable, thisTargetIDField, thisID, "", -1, deleteMode
                        'voiceUpdateVoiceDatabase thisID, "", -1, deleteMode
                    Else
                        executeQuery_SQL "songs", "UPDATE " & thisSourceTable & " SET valid = 0 WHERE " & thisSourceIDField & " = " & thisID
                        deleteThisFile thisSourceFile
                    End If
        
                    If thisID = soundID Then selectedVoiceIsBetweenGroup = True
                End If
            Next lRow
            .Redraw = True
        End With
        
        'if selected dragndropped is not between multi selection then force move that voice too
        If selectedVoiceIsBetweenGroup = False Then
        
            thisSourceFile = thisSourceDir & get42SoundPath(selFlag, soundID) & ".rad"
            thisTargetFile = thisTargetDir & get42SoundPath(selFlag, soundID) & ".rad"
            
            If directionIs <> "finaldelete" Then
                If sFileExist(thisSourceFile) = True Then Call moveFile("archive_Voices", thisSourceFile, thisTargetFile)
                cloneOrCopyToAnotherTable_AnyTable selFlag, thisSourceTable, thisTargetTable, thisSourceIDField, thisTargetIDField, soundID, "move"
                updateSelectedDatabase selFlag, thisTargetTable, thisTargetIDField, soundID, "", -1, deleteMode
                'voiceUpdateVoiceDatabase soundID, "", -1, deleteMode
            Else
                executeQuery_SQL "songs", "UPDATE " & thisSourceTable & " SET valid = 0 WHERE " & thisSourceIDField & " = " & soundID
                deleteThisFile thisSourceFile
            End If
        End If
    End If
    
    If directionIs = "restoreback" And selFlag <> "D" Then executeQuery_SQL "songs", "set identity_insert " & thisTargetTable & " off"
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "deleteThisOrSelectedSound: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub sendSelectedSoundsToTrash(ByVal deleteMode As String, ByVal selFlag As String, ByVal soundID As Long)
On Error GoTo ErrorHandler
    
    Dim thisSourceDir As String
    Dim thisTargetDir As String
    
    Dim thisSourceFile As String
    Dim thisTargetFile As String
    
    Dim thisSourceTable As String
    Dim thisTargetTable As String
    
    Dim thisSourceIDField As String
    Dim thisTargetIDField As String
    
    'Debug.Print selFlag & " " & soundID
    
    thisSourceDir = getSoundPathByFlag(selFlag)
    thisTargetDir = getArchivingPathByFlag(selFlag)
    
    Select Case selFlag
        Case "D"
            thisSourceDir = defSongPath
            thisSourceDir = defSongPath
            
            thisSourceTable = defTblSong
            thisTargetTable = defTblSong_Archive
            
            thisSourceIDField = def_00_DataID
            thisTargetIDField = def_00_DataID
    
        Case "S"
            thisSourceTable = defTblJingle
            thisTargetTable = defTblJingle_Archive
            
            thisSourceIDField = def_00_ID
            thisTargetIDField = def_00_ID_arch
        Case "V"
            thisSourceTable = defTblVoice
            thisTargetTable = defTblVoice_Archive
                    
            thisSourceIDField = def_00_ID
            thisTargetIDField = def_00_ID_arch
    End Select
    
    thisSourceDir = Trim$(thisSourceDir)
    If Right$(thisSourceDir, 1) <> "\" Then thisSourceDir = thisSourceDir & "\"
    
    thisTargetDir = Trim$(thisTargetDir)
    If Right$(thisTargetDir, 1) <> "\" Then thisTargetDir = thisTargetDir & "\"
    
    thisSourceFile = thisSourceDir & get42SoundPath(selFlag, soundID) & ".rad"
    thisTargetFile = thisTargetDir & get42SoundPath(selFlag, soundID) & ".rad"
    
    'Debug.Print thisSourceFile & " " & thisTargetFile
    
    If sFileExist(thisSourceFile) = True Then Call moveFile("archive_Voices", thisSourceFile, thisTargetFile)
    cloneOrCopyToAnotherTable_AnyTable selFlag, thisSourceTable, thisTargetTable, thisSourceIDField, thisTargetIDField, soundID, "move"
    updateSelectedDatabase selFlag, thisTargetTable, thisTargetIDField, soundID, "", -1, deleteMode

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sendSelectedSoundsToTrash: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub deleteThisFile(ByVal selFile As String)
On Error GoTo ErrorHandler

    If sFileExist(selFile) = True Then
        removeFileAttr (selFile)
        Kill (selFile)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteThisFile: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub
