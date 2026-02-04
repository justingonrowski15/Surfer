Attribute VB_Name = "modComDB_MetaData"
Option Explicit

Public metaDataAddNew As Boolean
Public metaDataEdit As Boolean
Public metaDataChangeSound As Boolean

Public metaDataFlagIs As String
Public metaDataTableIs As String
Public metaDataCreationModeIs As String

Public metaDataRadioOwnerIsMain As Long
Public metaDataRadioOwnerIs(0 To 5) As Long

Public metaDataActualCategory(0 To 5) As Long
Public metaDataActualCategoryTitle(0 To 5) As String        ' recorder asks actual voice category on load
Public metaDataActualRadioOwner(0 To 5) As Long

Public metaDataActualID_Song As Long
Public metaDataActualID_Song_DataID As Long
Public metaDataActualID_Jingle As Long
Public metaDataActualID_CLX As Long
Public metaDataActualID_Voice As Long
Public metaDataActualID_Ads As Long

Public metaDataLogObjectID As Integer


'**************************************************
' usefull info
'**************************************************
' Cue editor addnew
' frm42MetaData dsCmDlg_FileSelected
' setCueEditorVisibleLayout True
' Call openThisFileInCueEditor("song", 0, FileName)
' whichCue = openWhat
' .cueEditorID = selID
' resizeCueEditor frmEmbedCueEditor
' Call .cueEditor_loadSound(selFile)
' Amp3Cue.Waveform.AnalyzeFullSound 0, WAVEFORM_RES_MAXIMUM
' Amp3Cue_WaveAnalysisStop
' If metaDataAddNew = False AND metaDataChangeSound = False Then soundLoaded = openLoop(cueEditorID, m_nLoopEndPosInMs)
' Else: LOOP_PowerIntroID = 0 ' reset all Loop values

'**************************************************
' save new sound
'**************************************************
' setMetaDataControlDefaultValuesByFlag

Public Sub setFormBackAsActual(selForm As Form)
On Error GoTo ErrorHandler
    
    With selForm
        ' normal
        .WindowState = 0
        Call OnTop(selForm)
        Call NotOnTop(selForm)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setFormBackAsActual: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub initMetaData_AtStart()
On Error GoTo ErrorHandler
    
    With frm42MetaData
        ' 00_basic
        'fillDataCombo_Songs .cboMetaData_00_TitleType, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataTitleType & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "titleType"
        fillDataCombo_Structure .cboMetaData_00_Editor(1), "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        fillDataCombo_Structure .cboMetaData_00_Editor(2), "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        
        
        fillDataCombo_Songs .cboMetaData_00_Performer(1), Query_Select_Table_Performer, "performer1"
        fillDataCombo_Songs .cboMetaData_00_Performer(2), Query_Select_Table_Performer, "performer2"
        fillDataCombo_Songs .cboMetaData_00_Performer(3), Query_Select_Table_Performer, "performer3"
       
        
        fillDataCombo_Songs .cboMetaData_00_Language, Query_Select_Table_Language, "language"
        
        fillDataCombo_Songs .cboMetaData_00_Album, Query_Select_Table_Media, "album"
        
        
        fillDataCombo_Songs .cboMetaData_00_Publisher, Query_Select_Table_Publisher, "publisher"

        fillDataCombo_Songs .cboMetaData_00_Author(1), Query_Select_Table_Author, "author1"
        fillDataCombo_Songs .cboMetaData_00_Author(2), Query_Select_Table_Author, "author2"
        fillDataCombo_Songs .cboMetaData_00_Author(3), Query_Select_Table_Author, "author3"
        

        
        ' 01_contents
        fillDataCombo_Songs .cboMetaData_01_Genre, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataGenre & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "genre"
        
        ' 02_msm
        fillDataCombo_Songs .cboMetaData_02_Contributor, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataContributor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "contributor"
        
        ' 03_production
        fillDataCombo_Songs .cboMetaData_03_Source, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSource & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "source"
        fillDataCombo_Songs .cboMetaData_03_SourceHolder, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSourceHolder & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "SourceHolder"
        fillDataCombo_Songs .cboMetaData_03_Quality, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataQuality & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "Quality"
        
        fillDataCombo_Structure .cboMetaData_03_ArchiveRecorder, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        fillDataCombo_Structure .cboMetaData_03_Reviewer, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        
        ' 04_ontheair
        fillDataCombo_Structure .cboMetaData_04_OnAirFirstRadio, "SELECT " & defRadioID & " AS IDF, " & defRadioTitle & " AS TIF FROM " & defTblRadios & " ORDER BY " & defRadioTitle & " ASC", "first radio radio title"
        fillDataCombo_Structure .cboMetaData_04_OnAirLastRadio, "SELECT " & defRadioID & " AS IDF, " & defRadioTitle & " AS TIF FROM " & defTblRadios & " ORDER BY " & defRadioTitle & " ASC", "last radio radio title"
        fillDataCombo_Structure .cboMetaData_04_OnAirFurtherRadio, "SELECT " & defRadioID & " AS IDF, " & defRadioTitle & " AS TIF FROM " & defTblRadios & " ORDER BY " & defRadioTitle & " ASC", "further radio radio title"
        
        ' 05_contact
        fillDataCombo_Songs .cboMetaData_05_ContactType, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataContactType & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "ContactType"
        fillDataCombo_Songs .cboMetaData_05_OriginPlace, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataOriginPlace & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "OriginPlace"
        fillDataCombo_Songs .cboMetaData_05_OriginTime, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataOriginTime & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "OriginTime"
        fillDataCombo_Songs .cboMetaData_05_Rights, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataRights & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "Rights"
        fillDataCombo_Songs .cboMetaData_05_PermissionInternal, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPermissionInternal & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "PermissionInternal"
        fillDataCombo_Songs .cboMetaData_05_PermissionExternal, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPermissionExternal & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "PermissionExternal"
        
        ' 07_songs
        fillDataCombo_Songs .cboMetaData_07_Style, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongStyle & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "style"
        fillDataCombo_Songs .cboMetaData_07_Tempo, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongTempo & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "tempo"

        
        
        ' fill non database bound datacombos
        fillDataCombo_Structure_OwnerRadio .cboMetaData_07_OwnerRadio
        fillDataCombo_Structure_OwnerRadio .cboMetaData_07_OwnerRadio_CLX
        
        fillDataCombo_Genres .cboMetaData_00_Genre
        
        fillDataCombo_Ages .cbo_00_Ages
        fillDataCombo_Ages .cbo_00_Ages_CLX
        
        fillDataCombo_PublicService .cboMetaData_00_PublicService
        fillDataCombo_ProgramType .cbo_00_ProgramType
        
        fillDataCombo_PublicService .cboMetaData_00_PublicService_CLX
        fillDataCombo_ProgramTypeForCLX .cboMetaData_00_ProgramType_CLX
        
        
        fillDataCombo_Songs_CollabMode .cboCollab(0)
        fillDataCombo_Songs_CollabMode .cboCollab(1)
        
        fillDataCombo_Songs_PerformerRole .cboMetaData_00_Role
        
        fillDataCombo_Songs_HighCat .cboMetaData_07_HighCat
        fillDataCombo_Songs_Fit .cboMetaData_07_Fit
        
        fillDataCombo_Songs_StartingMode .cboMetaData_07_StartingMode
        fillDataCombo_Songs_endingMode .cboMetaData_07_EndingMode
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initMetaData_AtStart: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Function getMainGroupIDByFlag(ByVal selFlag As String) As Long
On Error GoTo ErrorHandler
    
    Select Case selFlag
        Case "D"
            getMainGroupIDByFlag = metaDataActualCategory(0)
        Case "S"
            getMainGroupIDByFlag = metaDataActualCategory(2)
        Case "C"
            getMainGroupIDByFlag = metaDataActualCategory(3)
        Case "V"
            getMainGroupIDByFlag = metaDataActualCategory(4)
    End Select
            
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getMainGroupIDByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Sub openMainGroupByFlag(calledFrom As String, ByVal selFlag As String, ByVal selCategory As Long, selRadioFilter As Long)
On Error GoTo ErrorHandler
    
    ' selCategory is category from browser
     
    Dim query As String
    
'    AdminWrite "--------------------"
'    AdminWrite "openMainGroupByFlag " & calledFrom
'    AdminWrite "metaDataRadioOwnerIs(0): " & metaDataRadioOwnerIs(0)
'    AdminWrite "metaDataRadioOwnerIs(2): " & metaDataRadioOwnerIs(2)
'    AdminWrite "metaDataRadioOwnerIs(3): " & metaDataRadioOwnerIs(3)
'    AdminWrite "metaDataRadioOwnerIs(4): " & metaDataRadioOwnerIs(4)
    
    
    With frm42MetaData
        Select Case selFlag
            Case "D"
                query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongCategory
                query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
                
                If Len(QUERY_songCategory_CAT_VIS) > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_ID & " NOT IN (" & QUERY_songCategory_CAT_VIS & ")"
                
                ' called from cboMetaData_07_OwnerRadio_Click
                If selRadioFilter <> -1 Then query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = " & selRadioFilter
    
                query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"
                
                fillDataCombo_Songs .cboMetaData_07_MainGroup, query, "openMainGroupByFlag: category"
                If selCategory > 0 Then SelectItemDataInDBCombo .cboMetaData_07_MainGroup, selCategory
            
            Case "S"
                query = "SELECT " & defSignalGroupsID & " AS IDF, " & defSignalGroupsTitle & " AS TIF FROM " & defTblSignalGroups
                query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
                
                If Len(QUERY_jingleGroup_CAT_VIS) > 0 Then query = query & " AND " & defSignalGroupsID & " NOT IN (" & QUERY_jingleGroup_CAT_VIS & ")"
                
                ' called from cboMetaData_07_OwnerRadio_Click
                If selRadioFilter <> -1 Then query = query & " AND " & defSignalGroupsOwnRadio & " = " & selRadioFilter
                
                query = query & " ORDER BY " & defSignalGroupsTitle & " ASC"
                
                fillDataCombo_Structure .cboMetaData_07_MainGroup, query, "openMainGroupByFlag: jingle group"
                If selCategory > 0 Then SelectItemDataInDBCombo .cboMetaData_07_MainGroup, selCategory
            
            Case "C"
                query = "SELECT " & defCLXGroupsID & " AS IDF, " & defCLXGroupsTitle & " AS TIF FROM " & defTblCLXGroups
                query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
                    
                If Len(QUERY_clxGroup_CAT_VIS) > 0 Then query = query & " AND " & defCLXGroupsID & " NOT IN (" & QUERY_clxGroup_CAT_VIS & ")"
                    
                ' called from cboMetaData_07_OwnerRadio_Click
                If selRadioFilter <> -1 Then query = query & " AND " & defCLXGroupsOwnRadio & " = " & selRadioFilter ' & " OR " & defCLXGroupsOwnRadio & " = 0"
                
                query = query & " ORDER BY " & defCLXGroupsTitle & " ASC"
                         
                fillDataCombo_Structure .cboMetaData_07_MainGroup_CLX, query, "openMainGroupByFlag: clx group"
                If selCategory > 0 Then SelectItemDataInDBCombo .cboMetaData_07_MainGroup_CLX, selCategory
            
            Case "V"
                query = "SELECT " & defVoiceGroupsID & " AS IDF, " & defVoiceGroupsTitle & " AS TIF FROM " & defTblVoiceGroups
                query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
                
                If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"
                
                ' called from cboMetaData_07_OwnerRadio_Click
                If selRadioFilter <> -1 Then query = query & " AND " & defVoiceGroupsOwnRadio & " = " & selRadioFilter ' & " OR " & defVoiceGroupsOwnRadio & " = 0"
                
                query = query & " ORDER BY " & defVoiceGroupsTitle & " ASC"
                
                fillDataCombo_Structure .cboMetaData_07_MainGroup, query, "openMainGroupByFlag: voice group"
                If selCategory > 0 Then SelectItemDataInDBCombo .cboMetaData_07_MainGroup, selCategory
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openMainGroupByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub actMetaDataButton(buttonAction As String, isEnabled As Boolean)
On Error GoTo ErrorHandler
    
    Dim mainCategory As Long
    
    
    
    With frm42MetaData
        mainCategory = getDataCBO_ID(.cboMetaData_07_MainGroup)
        
        Select Case buttonAction
            Case "new"
                setButton .btnVoiceNew, isEnabled, &H80FF&
            Case "change"
                setButton .btnVoiceChange, isEnabled, &H80FF&
            Case "save"
                setButton .btnVoiceSave, isEnabled, &HC000&
            Case "edit"
                setButton .btnVoiceEdit, isEnabled, &H80FF&
            Case "cancel"
                setButton .btnVoiceCancel, isEnabled, &H808080
            Case "delete"
                'Debug.Print "actMetaDataButton delete arrived, value is: " & isEnabled
                'Debug.Print "category: " & mainCategory
                If metaDataFlagIs <> "C" Then
                    If isEnabled = True Then
                        setButton .btnVoiceDelete, enableDeleteByFlag(mainCategory), &HFF&
                    Else
                        setButton .btnVoiceDelete, isEnabled, &HFF&
                    End If
                Else
                    setButton .btnVoiceDelete, False, &HFF&
                End If
            Case Else
                
        End Select
    End With
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "actMetaDataButton: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Function enableDeleteByFlag(selCategory As Long) As Boolean
On Error GoTo ErrorHandler
    
    Select Case metaDataFlagIs
        Case "D"
            enableDeleteByFlag = songCategoryArray_ITEM_DEL(selCategory)
        Case "S"
            enableDeleteByFlag = jingleGroupArray_ITEM_DEL(selCategory)
        Case "C"
            enableDeleteByFlag = clxGroupArray_ITEM_DEL(selCategory)
        Case "V"
            enableDeleteByFlag = voiceGroupArray_ITEM_DEL(selCategory)
        Case "R"
            enableDeleteByFlag = False
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableDeleteByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function enableNewButtonByFlag() As Boolean
On Error GoTo ErrorHandler
    
    Select Case metaDataFlagIs
        Case "D"
            enableNewButtonByFlag = CAN_ADD_NEW_SONG
        Case "S"
            enableNewButtonByFlag = CAN_ADD_NEW_JINGLE
        Case "C"
            enableNewButtonByFlag = CAN_ADD_NEW_CLX
        Case "V"
            enableNewButtonByFlag = CAN_ADD_NEW_VOICE
        Case "R"
            enableNewButtonByFlag = CAN_ADD_NEW_AD
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableNewButtonByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function enableEditButtonByFlag(selCategory As Long) As Boolean
On Error GoTo ErrorHandler
    
    Select Case metaDataFlagIs
        Case "D"
            enableEditButtonByFlag = songCategoryArray_ITEM_MOD(selCategory)
        Case "S"
            enableEditButtonByFlag = jingleGroupArray_ITEM_MOD(selCategory)
        Case "C"
            enableEditButtonByFlag = clxGroupArray_ITEM_MOD(selCategory)
        Case "V"
            enableEditButtonByFlag = voiceGroupArray_ITEM_MOD(selCategory)
        Case "R"
            enableEditButtonByFlag = songCategoryArray_ITEM_MOD(selCategory)
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableModifyButtonByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function enableChangeButtonByFlag(selCategory As Long) As Boolean
On Error GoTo ErrorHandler
    
    Select Case metaDataFlagIs
        Case "D"
            enableChangeButtonByFlag = songCategoryArray_ITEM_MOD(selCategory)
        Case "S"
            enableChangeButtonByFlag = jingleGroupArray_ITEM_MOD(selCategory)
        Case "C"
            enableChangeButtonByFlag = False
        Case "V"
            enableChangeButtonByFlag = voiceGroupArray_ITEM_MOD(selCategory)
        Case "R"
            enableChangeButtonByFlag = False
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableModifyButtonByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

'Private Function enableChangeButtonByFlag() As Boolean
'On Error GoTo ErrorHandler
'
'    Select Case metaDataFlagIs
'        Case "D", "S", "V"
'            enableChangeButtonByFlag = True
'        Case "R"
'            enableChangeButtonByFlag = False
'        Case "C"
'            enableChangeButtonByFlag = False
'    End Select
'
'Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "enableChangeButtonByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
'End Function

Private Function enableDeleteButtonByFlag() As Boolean
On Error GoTo ErrorHandler
    
    Select Case metaDataFlagIs
        Case "D", "S", "V", "C"
            enableDeleteButtonByFlag = True
        Case "R"
            enableDeleteButtonByFlag = False
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableDeleteButtonByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Sub performMetaDataAction(buttonAction As String)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    Dim dataID As Long
                
    With frm42MetaData
        Select Case buttonAction
            Case "open-noid"
                actMetaDataButton "new", enableNewButtonByFlag
                
                actMetaDataButton "change", False
                actMetaDataButton "edit", False
                actMetaDataButton "save", False
                actMetaDataButton "cancel", False
                actMetaDataButton "delete", False
                                
                setMetaDataControlValues "clear"
                enableOrDisableMetaDataControls False
                
                markMetaDataFlag metaDataFlagIs
                setMetaDataLayoutByFlag metaDataFlagIs
                openMainGroupByFlag "performMetaDataAction", metaDataFlagIs, getMainGroupIDByFlag(metaDataFlagIs), -1
                
            Case "open"
                
                
                setMetaDataControlValues "clear"
                enableOrDisableMetaDataControls False
                
                markMetaDataFlag metaDataFlagIs
                setMetaDataLayoutByFlag metaDataFlagIs
                openMainGroupByFlag "performMetaDataAction", metaDataFlagIs, getMainGroupIDByFlag(metaDataFlagIs), -1
                
                actMetaDataButton "new", enableNewButtonByFlag
                actMetaDataButton "change", enableChangeButtonByFlag(getDataCBO_ID(.cboMetaData_07_MainGroup))
                actMetaDataButton "edit", enableEditButtonByFlag(getDataCBO_ID(.cboMetaData_07_MainGroup))
                actMetaDataButton "save", False
                actMetaDataButton "cancel", False
                actMetaDataButton "delete", enableDeleteButtonByFlag
                
            Case "new"
                metaDataAddNew = True
                metaDataEdit = False
                metaDataChangeSound = False
                
                setMetaDataControlValues "clear"
                setMetaDataControlDefaultValuesByFlag
                enableOrDisableMetaDataControls True
                
                
                markMetaDataFlag metaDataFlagIs
                setMetaDataLayoutByFlag metaDataFlagIs
                openMainGroupByFlag "performMetaDataAction", metaDataFlagIs, getMainGroupIDByFlag(metaDataFlagIs), -1
                
                actMetaDataButton "new", False
                actMetaDataButton "change", False
                actMetaDataButton "edit", False
                actMetaDataButton "save", True
                actMetaDataButton "cancel", True
                actMetaDataButton "delete", False
                
                'MsgBox ""
                
                OffPFL
                If metaDataFlagIs <> "C" Then
                    frm42MetaData.DialogMetaData
                Else

                    DataGetJinglesForCLX

                    .txtMetaData_07_CLX_ReferenceLength.text = "00:30"
                    If frm42MetaData.txtMetaData_07_CLX_Title.Locked = False Then frm42MetaData.txtMetaData_07_CLX_Title.SetFocus
                End If
                
            Case "cancel"
                
                metaDataAddNew = False
                metaDataEdit = False
                metaDataChangeSound = False

                enableOrDisableMetaDataControls False

                actMetaDataButton "new", enableNewButtonByFlag
                actMetaDataButton "save", False
                actMetaDataButton "cancel", False

                If checkLongNumeric(.lblMetaDataID.Tag) = 0 Then
                    ' new
                    actMetaDataButton "change", False
                    actMetaDataButton "edit", False
                    actMetaDataButton "delete", False
                Else
                    ' existing
                    actMetaDataButton "change", enableChangeButtonByFlag(getDataCBO_ID(.cboMetaData_07_MainGroup))
                    actMetaDataButton "edit", True
                    actMetaDataButton "delete", enableDeleteButtonByFlag
                End If
            
            Case "save"
               
                Dim sourceFile As String
                Dim targetFile As String
                
                '.fraMetadataProgressbar.Visible = True
                '.lblMetadataProgressAction.Caption = sysCaptions_common_metadata(250) '"Hanganyag mentése"
                '.pgbMetadata.value = 0
                'DoEvents
                
                actMetaDataButton "save", False
                
                If .pctForm(9).Visible = True Then
                    Call .frmEmbedCueEditor.CommandOK_Click
                End If
                
                If metaDataEdit = True Then
                    ID = checkLongNumeric(.lblMetaDataID.Tag)
                    
                    If metaDataFlagIs = "D" Then dataID = metaDataActualID_Song_DataID
                    If metaDataFlagIs <> "C" Then
                        .fraMetadataProgressbar.Visible = True
                        .fraMetadataProgressbar.ZOrder 0
                        .pgbMetadata.value = 0
                        .lblMetadataProgressAction.Caption = sysCaptions_common_metadata(250) '"Hanganyag mentése"
                        DoEvents
                        saveThisSound ID, dataID

                        Select Case metaDataFlagIs
                            Case "D"
                                
                            Case "S"
                                dataID = ID
                            Case "V"
                                dataID = ID
                            Case "R"
                                dataID = ID
                        End Select
                        
                        If metaDataChangeSound = True Then
                            'Debug.Print "metaDataChangeSound"
                          
                            sourceFile = .txtMetaData_00_Path.text
                            targetFile = GetTotalPath(metaDataFlagIs, dataID)
                            
                            .fraMetadataProgressbar.Visible = True
                            .fraMetadataProgressbar.ZOrder 0
                            Call CopyFast(sourceFile, targetFile, .pgbMetadata)
                            .createPeekFile targetFile
                        End If
                    Else
                        saveThisCLX ID
                    End If
                    
                Else
                    If metaDataFlagIs <> "C" Then
                        .fraMetadataProgressbar.Visible = True
                        .fraMetadataProgressbar.ZOrder 0
                        .lblMetadataProgressAction.Caption = sysCaptions_common_metadata(250) '"Hanganyag mentése"
                        .pgbMetadata.value = 0
                        DoEvents
                    End If
                    
                    Select Case metaDataFlagIs
                        Case "D"
                            dataID = getNextSongID
                            ID = saveThisSound(0, dataID)
                            metaDataActualID_Song = ID
                            metaDataActualID_Song_DataID = dataID
                        Case "S"
                            ID = saveThisSound(0, 0)
                            dataID = ID
                            metaDataActualID_Jingle = ID
                        Case "V"
                            ID = saveThisSound(0, 0)
                            dataID = ID
                            metaDataActualID_Voice = ID
                        Case "C"
                            ID = saveThisCLX(0)
                            metaDataActualID_CLX = ID
                        Case "R"
                            ID = saveThisSound(0, 0)
                            dataID = ID
                            metaDataActualID_Ads = ID
                    End Select
                    
                    If metaDataFlagIs <> "C" Then
                        sourceFile = .txtMetaData_00_Path.text
                        targetFile = GetTotalPath(metaDataFlagIs, dataID)
                        
                        .fraMetadataProgressbar.Visible = True
                        .fraMetadataProgressbar.ZOrder 0
                        Call CopyFast(sourceFile, targetFile, .pgbMetadata)
                        .createPeekFile targetFile
                    End If
                End If
                
                .fraMetadataProgressbar.Visible = False
                
                Select Case metaDataFlagIs
                    Case "D"
                        openThisSound ID, dataID
                    Case "C"
                        openThisCLX ID
                    Case Else
                        openThisSound ID, 0
                End Select
                  
                    
                setMetaDataControlValues "show"
                enableOrDisableMetaDataControls False
                
                actMetaDataButton "all", True
                
                actMetaDataButton "new", enableNewButtonByFlag
                actMetaDataButton "change", enableChangeButtonByFlag(getDataCBO_ID(.cboMetaData_07_MainGroup))
                
                actMetaDataButton "edit", True
                actMetaDataButton "save", False
                actMetaDataButton "cancel", False
                actMetaDataButton "delete", enableDeleteButtonByFlag
                
            
            Case "change"
                metaDataAddNew = False
                metaDataEdit = True
                metaDataChangeSound = True
                
                setMetaDataControlValues "edit"
                enableOrDisableMetaDataControls True
                
                
                actMetaDataButton "all", True
                actMetaDataButton "new", False
                actMetaDataButton "change", False
                actMetaDataButton "edit", False
                actMetaDataButton "save", True
                actMetaDataButton "cancel", True
                actMetaDataButton "delete", False
                
                OffPFL
                If metaDataFlagIs <> "C" Then frm42MetaData.DialogMetaData
            
            Case "edit"
                metaDataAddNew = False
                metaDataEdit = True
                metaDataChangeSound = False
                
                setMetaDataControlValues "edit"
                enableOrDisableMetaDataControls True
                
                enableCueEditorBy_Flag_Button_Permission buttonAction, metaDataFlagIs
                
                'Call frm42NewsEditor.colorSSourceHighlight(frm42NewsEditor.flxNewsList, frm42NewsEditor.sSourceRowNews, frm42NewsEditor.sSourceRowNews, 27)
                
                 actMetaDataButton "all", True
                 actMetaDataButton "new", False
                 actMetaDataButton "change", False
                 actMetaDataButton "edit", False
                 actMetaDataButton "save", True
                 actMetaDataButton "cancel", True
                 actMetaDataButton "delete", False
                 
                 If metaDataFlagIs = "C" Then DataGetJinglesForCLX
                 
            Case "delete"
                Select Case metaDataFlagIs
                    Case "D"
                        dataID = metaDataActualID_Song_DataID
                    Case "S"
                        dataID = metaDataActualID_Jingle
                    Case "C"
                        dataID = metaDataActualID_CLX
                    Case "V"
                        dataID = metaDataActualID_Voice
                    Case "R"
                        dataID = metaDataActualID_Ads
                End Select
                    
                If dataID > 0 Then
                    sendSelectedSoundsToTrash "Törlés MAM-ban", metaDataFlagIs, dataID
                    performMetaDataAction "open-noid"
                    
                    Select Case metaDataFlagIs
                        Case "D"
                            Call WriteDatabaseUpdated("songs")
                            If sSourceSelectedIndex = 0 Then Call Refresh_Database(0, True)
                        Case "S"
                            Call WriteDatabaseUpdated("jingles")
                            If sSourceSelectedIndex = 2 Then Call Refresh_Database(2, True)
                        Case "C"
                            Call WriteDatabaseUpdated("clx")
                            If sSourceSelectedIndex = 3 Then Call Refresh_Database(3, True)
                        Case "V"
                            Call WriteDatabaseUpdated("voices")
                            If sSourceSelectedIndex = 4 Then Call Refresh_Database(4, True)
                    End Select
                End If
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "performMetaDataAction: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub enableCueEditorBy_Flag_Button_Permission(selButtonAction As String, selMetaDataFlagIs As String)
On Error GoTo ErrorHandler
    
'    Dim btnIsEnabled As Boolean
'
'    With frm42MetaData
'        Select Case selButtonAction
'            Case "edit"
'                Select Case selMetaDataFlagIs
'                    Case "D"
'                       .btnMenu(9).Visible = PERM_APP_12_mam_09_D
'                    Case "S"
'                        .btnMenu(9).Visible = PERM_APP_12_mam_09_S
'                    Case Else
'                        .btnMenu(9).Visible = False
'                End Select
'
'            Case Else
'                .btnMenu(9).Visible = False
'            End Select
'
'
'    End With
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableCueEditorBy_Flag_Button_Permission: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Function checkMetaDataFill() As Boolean
On Error GoTo ErrorHandler
    
    Dim errStr As String
    
    With frm42MetaData
'        If Len(Trim(.cboNewsFeedRadio.text)) < 2 Then
'            .cboNewsFeedRadio.backColor = vbRed
'            errStr = errStr & .lblNewsFeedRadio_Label.Caption & vbNewLine
'        End If
'
'        If Len(Trim(.cboNewsFeedGroup.text)) < 2 Then
'            .cboNewsFeedGroup.backColor = vbRed
'            errStr = errStr & .lblNewsFeedGroup_Label.Caption & vbNewLine
'        End If
'
'        If Len(Trim(.cboNewsFeedCategory.text)) < 2 Then
'            .cboNewsFeedCategory.backColor = vbRed
'            errStr = errStr & .lblNewsFeedCategory_Label.Caption & vbNewLine
'        End If
'
'        If Len(Trim(.txtNewsFeedTitle.text)) < 2 Then
'            .txtNewsFeedTitle.backColor = vbRed
'            errStr = errStr & Trim(.lblNewsFeedTitle2_Label.Caption) & vbNewLine
'        End If
        
    End With
    
    If Len(errStr) > 0 Then
        MsgBox sysCaptions_common_warning(26) & vbNewLine & errStr, vbCritical, defApplicationName
        '"Töltse ki a kötelezõ adatokat!"
    Else
        checkMetaDataFill = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkMetaDataFill: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function


Public Sub openThisSound(ID As Long, dataID As Long)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    Dim thisTitle As String
    Dim thisFile As String
    Dim todayDay As String
    
    ' by songs soundID is dataID
    Dim soundID As Long
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    'Debug.Print "ID: " & ID & " dataID: " & dataID
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "select * from " & metaDataTableIs & " WHERE " & def_00_ID & "=" & ID, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If rs.RecordCount = 0 Then
        rs.close
        Set rs = Nothing
        Exit Sub
    End If
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    If metaDataFlagIs = "D" Then
        soundID = dataID
    Else
        soundID = ID
    End If
    
    With frm42MetaData
        .Visible = True
        DoEvents
        .ZOrder 0
        
        ' caption
        thisTitle = setDatabaseTextFieldSingleLineDisplay("" & rs(def_00_Title))
        thisFile = GetTotalPath(metaDataFlagIs, soundID)
          
        .Caption = thisTitle
        .lblMetaDataTitle.Caption = " " & thisTitle
        
        .lblMetaDataID.Caption = " " & soundID
        .lblMetaDataID.Tag = ID
        
        .lblMetaDataCreatedUpdated(0).Caption = " " & Format(UnixToNormal(rs(def_03_RecordDate)), "yyyy.mm.dd HH:nn:ss") & " " & getThisUser(rs(def_03_RecordUser))
        .lblMetaDataCreatedUpdated(1).Caption = " " & Format(UnixToNormal(rs(def_03_RecordModifyDate)), "yyyy.mm.dd HH:nn:ss") & " " & getThisUser(rs(def_03_RecordModifyUser))
        
        '00_basic
        ' left
        .txtMetaData_00_Title(0).text = thisTitle
        'SelectItemDataInDBCombo .cboMetaData_00_TitleType, rs(def_00_TitleType)
        '.txtMetaData_00_TitleType.text = .cboMetaData_00_TitleType.text
        
        .txtMetaData_00_Title(1).text = setDatabaseTextFieldDisplay("" & rs(def_00_TitleTranslated))
        .txtMetaData_00_Title(2).text = setDatabaseTextFieldDisplay("" & rs(def_00_TitleAlt))
        .txtMetaData_00_Title(3).text = setDatabaseTextFieldDisplay("" & rs(def_00_TitleItem))
        .txtMetaData_00_Title(4).text = setDatabaseTextFieldDisplay("" & rs(def_00_Version))
    
        .optClassification(rs(def_00_Classification)).value = True
        
        .txtMetaData_00_ExtID.text = setDatabaseTextFieldDisplay("" & rs(def_00_ExtID))
        .txtMetaData_00_OpusNr.text = setDatabaseTextFieldDisplay("" & rs(def_00_OpusNr))
        
        Select Case metaDataFlagIs
            'def_00_RadioID
            
            Case "D"
                SelectItemDataInDBCombo .cboMetaData_07_OwnerRadio, getAvailableElementLong(songCategoryRadioIDArray, rs(def_07_PrimCat))
                
                SelectItemDataInDBCombo .cboMetaData_07_MainGroup, rs(def_07_PrimCat)
                .txtMetaData_07_MainGroup.text = .cboMetaData_07_MainGroup.text
            
            Case "S"
                SelectItemDataInDBCombo .cboMetaData_07_OwnerRadio, getAvailableElementLong(jingleGroupRadioIDArray, rs(def_00_JingleGroup))
                
                SelectItemDataInDBCombo .cboMetaData_07_MainGroup, rs(def_00_JingleGroup)
                .txtMetaData_07_MainGroup.text = .cboMetaData_07_MainGroup.text
            
            Case "V"
                SelectItemDataInDBCombo .cboMetaData_07_OwnerRadio, getAvailableElementLong(voiceGroupRadioIDArray, rs(def_00_VoiceGroup))
                
                SelectItemDataInDBCombo .cboMetaData_07_MainGroup, rs(def_00_VoiceGroup)
                .txtMetaData_07_MainGroup.text = .cboMetaData_07_MainGroup.text
        End Select
        
        SelectItemDataInDBCombo .cboMetaData_00_Genre, rs(def_00_M_Genre)
        .txtMetaData_00_Genre.text = .cboMetaData_00_Genre.text
        
        SelectItemDataInDBCombo .cboMetaData_07_Style, checkNumeric(rs(def_07_Style))
        .txtMetaData_07_Style.text = .cboMetaData_07_Style.text
        
        SelectItemDataInDBCombo .cboMetaData_00_Language, rs(def_00_Language)
        .txtMetaData_00_Language.text = .cboMetaData_00_Language.text
        
        .optOrigin(rs(def_00_M_Origin)).value = True
        SelectItemDataInDBCombo .cbo_00_Ages, rs(def_00_M_Ages)
        
        .optMttv(rs(def_00_M_Mttv)).value = True
        SelectItemDataInDBCombo .cboMetaData_00_PublicService, rs(def_00_M_PublicService)
        
        .optOwnProduction(rs(def_00_M_OwnProduction)).value = True
        SelectItemDataInDBCombo .cbo_00_ProgramType, rs(def_00_M_ProgramType)
        
        .txtMetaData_00_Length.text = GetShortMSTime(rs(def_00_MSLength) / 1000)
        .txtMetaData_00_Format.text = GetInfosWithAttention_Universal(defSndCrdPFL, thisFile)
                
        .txtMetaData_00_Path.text = thisFile
        .txtMetaData_00_FileLength.text = GetFileLength(defSndCrdPFL, thisFile) ' GetShortMSTime2(rs(def_00_MSLength))
        
        'MsgBox thisFile
        
        If sFileExist(thisFile) = True Then
            .btnListenSound.Visible = True
            .btnExportSound.Visible = True
        Else
            .btnListenSound.Visible = False
            .btnExportSound.Visible = False
        End If
         
        .dtpMetaData_00_FirstDay.value = FormatDateTime(UnixToNormal(rs(def_00_FirstDay)), vbShortDate)
        .asxMetaData_00_FirstDay.Caption = .dtpMetaData_00_FirstDay.value & " " & GetDay(.dtpMetaData_00_FirstDay.value)
        
        .dtpMetaData_00_LastDay.value = FormatDateTime(UnixToNormal(rs(def_00_LastDay)), vbShortDate)
        .asxMetaData_00_LastDay.Caption = .dtpMetaData_00_LastDay.value & " " & GetDay(.dtpMetaData_00_LastDay.value)
        
        .dtpMetaData_00_DayOfDeletion.value = FormatDateTime(UnixToNormal(rs(def_00_DayOfDeletion)), vbShortDate)
        .asxMetaData_00_DayOfDeletion.Caption = .dtpMetaData_00_DayOfDeletion.value & " " & GetDay(.dtpMetaData_00_DayOfDeletion.value)

        .lblMetaData_00_Status.backColor = getSoundStatusColor(todayDay, .dtpMetaData_00_FirstDay.value, .dtpMetaData_00_LastDay.value, .dtpMetaData_00_DayOfDeletion.value)

        
        
        ' right
        SelectItemDataInDBCombo .cboMetaData_00_Performer(1), rs(def_00_Perf1ID)
        .txtMetaData_00_Performer(1).text = .cboMetaData_00_Performer(1).text
    
        SelectItemDataInDBCombo .cboMetaData_00_Performer(2), rs(def_00_Perf2ID)
        .txtMetaData_00_Performer(2).text = .cboMetaData_00_Performer(2).text
    
        SelectItemDataInDBCombo .cboMetaData_00_Performer(3), rs(def_00_Perf3ID)
        .txtMetaData_00_Performer(3).text = .cboMetaData_00_Performer(3).text
        
        ' here comes collab mode
        extractCollabCommand "" & rs(def_00_CollabMode)
    
        SelectItemDataInDBCombo .cboMetaData_00_Role, rs(def_00_PerfRole)
    
        .txtMetaData_00_AdditionalPerformers.text = "" & rs(def_00_AdditPerformers)

        SelectItemDataInDBCombo .cboMetaData_00_Album, rs(def_00_Media)
        .txtMetaData_00_Album.text = .cboMetaData_00_Album.text
        
        .txtMetaData_00_TrackNr.text = "" & rs(def_00_MediaTrackOrder)
        
        .txtMetaData_00_Year.text = rs(def_00_Year)
        .txtMetaData_00_Month.text = rs(def_00_Month)
        
        
        SelectItemDataInDBCombo .cboMetaData_00_Publisher, rs(def_00_Publisher)
        .txtMetaData_00_Publisher.text = .cboMetaData_00_Publisher.text
    
        SelectItemDataInDBCombo .cboMetaData_00_Author(1), rs(def_00_Author1)
        .txtMetaData_00_Author(1).text = .cboMetaData_00_Author(1).text
        
        SelectItemDataInDBCombo .cboMetaData_00_Author(2), rs(def_00_Author2)
        .txtMetaData_00_Author(2).text = .cboMetaData_00_Author(2).text
        
        SelectItemDataInDBCombo .cboMetaData_00_Author(3), rs(def_00_Author3)
        .txtMetaData_00_Author(3).text = .cboMetaData_00_Author(3).text
        
        'foreign!.txtMetaData_00_Authordata.t ext = ""'rs(def_00_Author_Data As String = "md_00_Author_Data"
        If InStr(1, rs(def_00_AdditAuthors), "|") = 0 Then
            .txtMetaData_00_AdditionalAuthors.text = setDatabaseTextFieldDisplay("" & rs(def_00_AdditAuthors))
        Else
            Dim strAuthorID As String
            Dim strAuthorIDs() As String
            Dim intCounter As Integer
            
            strAuthorIDs = Split(rs(def_00_AdditAuthors), "|")
            
            'If Not strAuthorIDs Is Nothing Then
                For intCounter = 0 To UBound(strAuthorIDs)
                    Dim strAuthor As String
                    strAuthor = Trim(DoGetAuthorName(strAuthorIDs(intCounter)))
                
                    If strAuthor <> "" Then
                        .txtMetaData_00_AdditionalAuthors.text = .txtMetaData_00_AdditionalAuthors.text & strAuthor
                        
                        If intCounter <> UBound(strAuthorIDs) Then
                            .txtMetaData_00_AdditionalAuthors.text = .txtMetaData_00_AdditionalAuthors.text & " / "
                        End If
                    End If
                Next
            'End If
        End If
        .txtMetaData_00_AuthorRole.text = setDatabaseTextFieldDisplay("" & rs(def_00_AuthorRole))
        
       

        ' 01_contents
        .rtfMetaData_01_Text.text = setDatabaseTextFieldDisplay("" & rs(def_01_Text))
        If metaDataFlagIs = "D" Then
            setThisSongWebPicture soundID, rs(def_00_Perf1ID)
        ElseIf metaDataFlagIs = "V" Then
            setThisVoiceWebPicture ID
        End If
        
        
        SelectItemDataInDBCombo .cboMetaData_01_Genre, rs(def_01_Genre)
        .txtMetaData_01_Genre.text = .cboMetaData_01_Genre.text
        
        .txtMetaData_01_KeyWords.text = setDatabaseTextFieldDisplay("" & rs(def_01_KeyWords))
        .rtfMetaData_01_Description.text = setDatabaseTextFieldDisplay("" & rs(def_01_Description))
        .txtMetaData_01_ShortInfo.text = setDatabaseTextFieldDisplay("" & rs(def_01_ShortInfo))

'        ' 02_msm
        SelectItemDataInDBCombo .cboMetaData_02_Contributor, rs(def_02_Contributor)
        .txtMetaData_02_Contributor.text = .cboMetaData_02_Contributor.text
        'foreign! rtfMetaData_02_ContributorData.text=""
        .txtMetaData_02_ContributorRole.text = setDatabaseTextFieldDisplay("" & rs(def_02_ContributorRole))
        .rtfMetaData_02_Cast.text = setDatabaseTextFieldDisplay("" & rs(def_02_Cast))
        
        SelectItemDataInDBCombo .cboMetaData_00_Editor(1), rs(def_00_Editor1)
        .txtMetaData_00_Editor(1).text = .cboMetaData_00_Editor(1).text
        
        SelectItemDataInDBCombo .cboMetaData_00_Editor(2), rs(def_00_Editor2)
        .txtMetaData_00_Editor(2).text = .cboMetaData_00_Editor(2).text

'        ' 03_production
        ' create record
        .asxMetaData_03_RecordDate.Caption = showNormalTimeFromUnixTime_DateAndTime(rs(def_03_RecordDate))
        .txtMetaData_03_RecordComputer.text = "" & rs(def_03_RecordComputer)
        .txtMetaData_03_RecordMode.text = "" & rs(def_03_RecordMode)
        .txtMetaData_03_RecorderUser.text = getThisUser(rs(def_03_RecordUser))

        ' modify record
        .asxMetaData_03_RecordModifyDate.Caption = showNormalTimeFromUnixTime_DateAndTime(rs(def_03_RecordModifyDate))
        .txtMetaData_03_RecordModifyComputer.text = "" & rs(def_03_RecordModifyComputer)
        .txtMetaData_03_RecordModifyMode.text = "" & rs(def_03_RecordModifyMode)
        .txtMetaData_03_RecordModifyUser.text = getThisUser(rs(def_03_RecordModifyUser))
        
        ' create data
        .asxMetaData_03_DataCreationDate.Caption = showNormalTimeFromUnixTime_DateAndTime(rs(def_03_DataCreationDate))
        .txtMetaData_03_DataCreationComputer.text = "" & rs(def_03_DataCreationComputer)
        .txtMetaData_03_DataCreationMode.text = "" & rs(def_03_DataCreationMode)
        .txtMetaData_03_DataCreationUser.text = getThisUser(rs(def_03_DataCreationUser))
        
        ' modify data
        .asxMetaData_03_DataModifyDate.Caption = showNormalTimeFromUnixTime_DateAndTime(rs(def_03_DataModifyDate))
        .txtMetaData_03_DataModifyComputer.text = "" & rs(def_03_DataModifyComputer)
        .txtMetaData_03_DataModifyMode.text = "" & rs(def_03_DataModifyMode)
        .txtMetaData_03_DataModifyUser.text = getThisUser(rs(def_03_DataModifyUser))
        
        SelectItemDataInDBCombo .cboMetaData_03_Source, rs(def_03_Source)
        .txtMetaData_03_Source.text = .cboMetaData_03_Source.text
        
        SelectItemDataInDBCombo .cboMetaData_03_SourceHolder, rs(def_03_SourceHolder)
        .txtMetaData_03_SourceHolder.text = .cboMetaData_03_SourceHolder.text
         
        SelectItemDataInDBCombo .cboMetaData_03_Quality, rs(def_03_Quality)
        .txtMetaData_03_Quality.text = .cboMetaData_03_Quality.text
        
        .txtMetaData_03_MFNID.text = setDatabaseTextFieldDisplay("" & rs(def_03_MFNID))
        
        SelectItemDataInDBCombo .cboMetaData_03_ArchiveRecorder, rs(def_03_ArchiveRecorder)
        .txtMetaData_03_ArchiveRecorder.text = .cboMetaData_03_ArchiveRecorder.text
        
        ' right
        SelectItemDataInDBCombo .cboMetaData_03_Reviewer, rs(def_03_Reviewer)
        .txtMetaData_03_Reviewer.text = .cboMetaData_03_Reviewer.text
       
        .dtpMetaData_03_ValidityDate.value = FormatDateTime(UnixToNormal(rs(def_03_ValidityDate)), vbShortDate) 'showNormalTimeFromUnixTime_OnlyDate(rs(def_03_ValidityDate))
        .asxMetaData_03_ValidityDate.Caption = .dtpMetaData_03_ValidityDate.value & " " & GetDay(.dtpMetaData_03_ValidityDate.value)
        
        .dtpMetaData_03_CopyrightExpirationDate.value = FormatDateTime(UnixToNormal(rs(def_03_CopyrightExpirationDate)), vbShortDate) 'showNormalTimeFromUnixTime_OnlyDate(rs(def_03_CopyrightExpirationDate))
        .asxMetaData_03_CopyrightExpirationDate.Caption = .dtpMetaData_03_CopyrightExpirationDate.value & " " & GetDay(.dtpMetaData_03_CopyrightExpirationDate.value)

'        ' 04_ontheair
        .dtpMetaData_04_OnAirFirstDate.value = FormatDateTime(UnixToNormal(rs(def_04_OnAirFirstDate)), vbShortDate) ''showNormalTimeFromUnixTime_OnlyDate(rs(def_04_OnAirFirstDate))
        .asxMetaData_04_OnAirFirstDate.Caption = .dtpMetaData_04_OnAirFirstDate.value & " " & GetDay(.dtpMetaData_04_OnAirFirstDate.value)
        
        .dtpMetaData_04_OnAirLastDate.value = FormatDateTime(UnixToNormal(rs(def_04_OnAirLastDate)), vbShortDate) ''showNormalTimeFromUnixTime_OnlyDate(rs(def_04_OnAirLastDate))
        .asxMetaData_04_OnAirLastDate.Caption = .dtpMetaData_04_OnAirLastDate.value & " " & GetDay(.dtpMetaData_04_OnAirLastDate.value)

        .dtpMetaData_04_OnAirFurtherDate.value = FormatDateTime(UnixToNormal(rs(def_04_OnAirFurtherDate)), vbShortDate) ''showNormalTimeFromUnixTime_OnlyDate(rs(def_04_OnAirFurtherDate))
        .asxMetaData_04_OnAirFurtherDate.Caption = .dtpMetaData_04_OnAirFurtherDate.value & " " & GetDay(.dtpMetaData_04_OnAirFurtherDate.value)
        
        If Len(rs(def_04_OnAirFirstTime)) = 6 Then
            .txtMetaData_04_OnAirFirstTime.text = Left$(rs(def_04_OnAirFirstTime), 2) & ":" & Mid$(rs(def_04_OnAirFirstTime), 3, 2) & ":" & Right$(rs(def_04_OnAirFirstTime), 2)
        Else
            .txtMetaData_04_OnAirFirstTime = ""
        End If
        
        If Len(rs(def_04_OnAirLastTime)) = 6 Then
            .txtMetaData_04_OnAirLastTime.text = Left$(rs(def_04_OnAirLastTime), 2) & ":" & Mid$(rs(def_04_OnAirLastTime), 3, 2) & ":" & Right$(rs(def_04_OnAirLastTime), 2)
        Else
            .txtMetaData_04_OnAirLastTime = ""
        End If
        
        If Len(rs(def_04_OnAirFurtherTime)) = 6 Then
            .txtMetaData_04_OnAirFurtherTime.text = Left$(rs(def_04_OnAirFurtherTime), 2) & ":" & Mid$(rs(def_04_OnAirFurtherTime), 3, 2) & ":" & Right$(rs(def_04_OnAirFurtherTime), 2)
        Else
            .txtMetaData_04_OnAirFurtherTime = ""
        End If
        
        SelectItemDataInDBCombo .cboMetaData_04_OnAirFirstRadio, rs(def_04_OnAirFirstRadio)
        .txtMetaData_04_OnAirFirstRadio.text = .cboMetaData_04_OnAirFirstRadio.text
        
        SelectItemDataInDBCombo .cboMetaData_04_OnAirLastRadio, rs(def_04_OnAirLastRadio)
        .txtMetaData_04_OnAirLastRadio.text = .cboMetaData_04_OnAirLastRadio.text
        
        SelectItemDataInDBCombo .cboMetaData_04_OnAirFurtherRadio, rs(def_04_OnAirFurtherRadio)
        .txtMetaData_04_OnAirFurtherRadio.text = .cboMetaData_04_OnAirFurtherRadio.text
'
'        ' 05_contact
        SelectItemDataInDBCombo .cboMetaData_05_ContactType, rs(def_05_ContactType)
        .txtMetaData_05_ContactType.text = .cboMetaData_05_ContactType.text
        
        SelectItemDataInDBCombo .cboMetaData_05_OriginPlace, rs(def_05_OriginPlace)
        .txtMetaData_05_OriginPlace.text = .cboMetaData_05_OriginPlace.text
        
        SelectItemDataInDBCombo .cboMetaData_05_OriginTime, rs(def_05_OriginTime)
        .txtMetaData_05_OriginTime.text = .cboMetaData_05_OriginTime.text
        
        SelectItemDataInDBCombo .cboMetaData_05_Rights, rs(def_05_Rights)
        .txtMetaData_05_Rights.text = .cboMetaData_05_Rights.text
        
        SelectItemDataInDBCombo .cboMetaData_05_PermissionInternal, rs(def_05_PermissionInternal)
        .txtMetaData_05_PermissionInternal.text = .cboMetaData_05_PermissionInternal.text
        
        SelectItemDataInDBCombo .cboMetaData_05_PermissionExternal, rs(def_05_PermissionExternal)
        .txtMetaData_05_PermissionExternal.text = .cboMetaData_05_PermissionExternal.text
        
'        ' 06_remark
        .txtMetaData_06_JobNumber.text = setDatabaseTextFieldDisplay("" & rs(def_06_JobNumber))
        .rtfMetaData_06_AdditionalInformation.text = setDatabaseTextFieldDisplay("" & rs(def_06_AdditionalInformation))
           
        
        ' 07_songs and jingles
        If metaDataFlagIs = "D" Then
            SelectItemDataInDBCombo .cboMetaData_07_HighCat, rs(def_07_HighCat)
            
            SelectItemDataInDBCombo .cboMetaData_07_Fit, rs(def_07_Fit)
                        
            SelectItemDataInDBCombo .cboMetaData_07_Tempo, rs(def_07_Tempo)
            .txtMetaData_07_Tempo.text = .cboMetaData_07_Tempo.text
            
            SelectItemDataInDBCombo .cboMetaData_07_StartingMode, rs(def_07_OpeningMode)
            SelectItemDataInDBCombo .cboMetaData_07_EndingMode, rs(def_07_ClosingMode)
            
            .txtMetaData_07_StartTempo.text = rs(def_07_StartTempo)
            .txtMetaData_07_EndTempo.text = rs(def_07_EndTempo)
            
            .txtMetaData_07_Bpm.text = rs(def_07_Bpm)
            
            .txtMetaData_07_StartCue.Tag = rs(def_07_StartCue)
            .txtMetaData_07_StartCue.text = GetShortMSTime(rs(def_07_StartCue) / 1000)
            
            .txtMetaData_07_LoopStart.Tag = rs(def_07_LoopStart)
            .txtMetaData_07_LoopStart.text = GetShortMSTime(rs(def_07_LoopStart) / 1000)
            
            .txtMetaData_07_LoopEnd.Tag = rs(def_07_LoopEnd)
            .txtMetaData_07_LoopEnd.text = GetShortMSTime(rs(def_07_LoopEnd) / 1000)
            
            .txtMetaData_07_HookStart.Tag = rs(def_07_HookStart)
            .txtMetaData_07_HookStart.text = GetShortMSTime(rs(def_07_HookStart) / 1000)
            
            .txtMetaData_07_HookEnd.Tag = rs(def_07_HookEnd)
            .txtMetaData_07_HookEnd.text = GetShortMSTime(rs(def_07_HookEnd) / 1000)
            
            
            .txtMetaData_07_EndCue.Tag = rs(def_07_EndCue)
            .txtMetaData_07_EndCue.text = GetShortMSTime(rs(def_07_EndCue) / 1000)
            
            .txtMetaData_07_TotalLength.Tag = rs(def_00_MSLength)
            .txtMetaData_07_TotalLength.text = GetShortMSTime(rs(def_00_MSLength) / 1000)
            
            .txtMetaData_07_Volume.Tag = rs(def_00_Volume)
            .txtMetaData_07_Volume.text = rs(def_00_Volume)
            
            ' right side
            setCheckBoxValueInverse .chkMetaData_07_SongIsVisible, rs(def_07_NotInList)
            setCheckBoxValueInverse .chkMetaData_07_SongIsActing, rs(def_07_NoPlay)
        End If
        
        ' 07_songs and jingles
        If metaDataFlagIs = "D" Or metaDataFlagIs = "S" Then
            .txtMetaData_07_JingleStartTempo.text = rs(def_07_StartTempo)
            .txtMetaData_07_JingleEndTempo.text = rs(def_07_EndTempo)
            
            .txtMetaData_07_Intro1.Tag = rs(def_07_Intro1)
            .txtMetaData_07_Intro1.text = GetShortMSTime(rs(def_07_Intro1) / 1000)
            
            .txtMetaData_07_NextCue.Tag = rs(def_07_NextCue)
            .txtMetaData_07_NextCue.text = GetShortMSTime(rs(def_07_NextCue) / 1000)
            
            .txtMetaData_07_FadeCue.Tag = rs(def_07_FadeCue)
            .txtMetaData_07_FadeCue.text = GetShortMSTime(rs(def_07_FadeCue) / 1000)
           
           
           
            Call showSoundFilterCommand("" & rs(def_07_FilterCommand))
            
        End If
        
        If metaDataFlagIs = "S" Then
            setCheckBoxValue .chkMetaData_07_SongIsActing, rs(def_07_InAutomatic)
        End If
        
    End With

    rs.close
    Set rs = Nothing
    
    AppLogWrite 3, metaDataLogObjectID, 10, thisTitle, "ID: " & ID, 0, 0, ""
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openThisSound: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume Next
End Sub

Public Function DoGetAuthorName(ByVal strAuthorName As String) As String
Dim rs As New ADODB.Recordset
DoGetAuthorName = ""
On Error GoTo ErrorHandler
    If IsNumeric(strAuthorName) Then
        If Not checkSQLDatabase("songs") Then
            Set rs = Nothing
            Exit Function
        End If
        
        rs.Open "SELECT TOP 1 title FROM tblMDAuthor WHERE ID = " & strAuthorName, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
        If Not rs.EOF Then
            rs.MoveFirst
        End If
    
        Do While Not rs.EOF
            DoGetAuthorName = rs.Fields("title").value
            rs.MoveNext
        Loop
        
        rs.close
    Else
        DoGetAuthorName = strAuthorName
    End If
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DoGetAuthorName: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume Next
    End Function

Private Sub extractCollabCommand(selCommand As String)
On Error GoTo ErrorHandler
    
    Dim collabArray() As String
    
    With frm42MetaData
        .cboCollab(0).text = ""
        .cboCollab(1).text = ""
    
        If Len(Trim(selCommand)) = 0 Then Exit Sub
    
        collabArray = Split(selCommand, "~")
    
        .cboCollab(0).text = getAvailableElementString(collabArray, 0)
        .cboCollab(1).text = getAvailableElementString(collabArray, 1)
    End With
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SSource extractCollabCommand: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'*****************************************************************
'*** when here change something, must change in followwing places too:
'*** modComDB_MetaData_Database: AddNewSound_Song (songs)
'*** modComDB_MetaData_Database: AddNewSound_OtherSound (voice, commercials, jingles)
'*****************************************************************

Public Function saveThisSound(ID As Long, dataID As Long) As Long
10    On Error GoTo ErrorHandler

          Dim rs As ADODB.Recordset
          Dim recordID As Long

          ' check frm42NETDatabase.conSQLSongs
20        If checkSQLDatabase("songs") = False Then
30            Set rs = Nothing
40            Exit Function
50        End If

'Debug.Print metaDataCreationModeIs

60        Set rs = New ADODB.Recordset
          
70        If metaDataAddNew = True Then
80            rs.CursorLocation = adUseServer
90            rs.Open metaDataTableIs, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
100           rs.AddNew
110       Else
120           rs.CursorLocation = adUseServer
130           rs.Open "select * from " & metaDataTableIs & " WHERE " & def_00_ID & "=" & ID, frm42NETDatabase.conSQLSongs, adOpenDynamic, adLockOptimistic
140       End If

150       With frm42MetaData
160           If metaDataFlagIs = "D" Then
170               If metaDataAddNew = True Then rs(def_00_DataID) = dataID
180           End If
              
              ' 00_
190           rs(def_00_Title) = setDatabaseTextFieldNews(.txtMetaData_00_Title(0).text, 0)
              
200           rs(def_00_TitleTranslated) = setDatabaseTextFieldNews(.txtMetaData_00_Title(1).text, 0) 'mnnh
210           rs(def_00_TitleAlt) = setDatabaseTextFieldNews(.txtMetaData_00_Title(2).text, 0)
220           rs(def_00_TitleItem) = setDatabaseTextFieldNews(.txtMetaData_00_Title(3).text, 0) 'mnnh
230           rs(def_00_Version) = setDatabaseTextFieldNews(.txtMetaData_00_Title(4).text, 0)
240           rs(def_00_TitleType) = 0 'checkLongNumeric(getDataCBO_ID(.cboMetaData_00_TitleType))
              
250           rs(def_00_Classification) = getClassificationValue 'mnnh
              
260           rs(def_00_ExtID) = setDatabaseTextFieldNews(.txtMetaData_00_ExtID.text, 0)
270           rs(def_00_OpusNr) = setDatabaseTextFieldNews(.txtMetaData_00_OpusNr, 0) 'mnnh
              
280           rs(def_00_RadioID) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_OwnerRadio))
              
290           Select Case metaDataFlagIs
                  Case "D"
300                   rs(def_07_PrimCat) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup))
310               Case "S"
320                   rs(def_00_JingleGroup) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup))
330               Case "V"
340                   rs(def_00_VoiceGroup) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup))
350           End Select
              
360           If sFileExist(.txtMetaData_00_Path.text) = True Then
370               rs(def_00_Format) = setDatabaseTextFieldNews(GetInfosWithAttention_Short_Universal(-1, .txtMetaData_00_Path.text), 58)
380           End If
               
390           rs(def_00_M_Genre) = checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Genre)) 'mnnh
400           rs(def_07_Style) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_Style))
              
410           rs(def_00_Language) = insertOrUseExistingData("00_Language", .cboMetaData_00_Language, defTblMetaDataLanguage)
420           rs(def_00_M_Origin) = getOriginValue 'mnnh
430           rs(def_00_M_Ages) = checkLongNumeric(getDataCBO_ID(.cbo_00_Ages)) 'mnnh
              
440           rs(def_00_M_Mttv) = getMttvValue 'mnnh
450           rs(def_00_M_PublicService) = checkLongNumeric(getDataCBO_ID(.cboMetaData_00_PublicService)) 'mnnh
              
460           rs(def_00_M_OwnProduction) = getOwnProductionValue 'mnnh
470           rs(def_00_M_ProgramType) = checkLongNumeric(getDataCBO_ID(.cbo_00_ProgramType)) 'mnnh
              
              ' not used yet
480           rs(def_00_M_CommunityMediaServiceType) = 0 'mnnh
              
              
              ' 00_ right
490           rs(def_00_Perf1ID) = insertOrUseExistingData("00_Performer1", .cboMetaData_00_Performer(1), defTblMetaDataPerformer)
500           rs(def_00_Perf2ID) = insertOrUseExistingData("00_Performer2", .cboMetaData_00_Performer(2), defTblMetaDataPerformer)
510           rs(def_00_Perf3ID) = insertOrUseExistingData("00_Performer3", .cboMetaData_00_Performer(3), defTblMetaDataPerformer)
                    
                    
520           rs(def_00_CollabMode) = setCollabCommand
530           rs(def_00_PerfRole) = checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Role))
                    
540           rs(def_00_AdditPerformers) = setDatabaseTextFieldNews(.txtMetaData_00_AdditionalPerformers.text, 0)
              
550           rs(def_00_Media) = insertOrUseExistingData("00_Album", .cboMetaData_00_Album, defTblMetaDataMedia)
560           rs(def_00_MediaTrackOrder) = setDatabaseTextFieldNews(.txtMetaData_00_TrackNr.text, 30) 'mnnh
              
570           rs(def_00_Year) = checkNumeric(.txtMetaData_00_Year.text)
580           rs(def_00_Month) = checkNumeric(.txtMetaData_00_Month.text) 'mnnh
                      
              
              
              
590           rs(def_00_Publisher) = insertOrUseExistingData("00_Publisher", .cboMetaData_00_Publisher, defTblMetaDataPublisher)
              
600           rs(def_00_Author1) = insertOrUseExistingData("00_Author1", .cboMetaData_00_Author(1), defTblMetaDataAuthor)
610           rs(def_00_Author2) = insertOrUseExistingData("00_Author2", .cboMetaData_00_Author(2), defTblMetaDataAuthor)
620           rs(def_00_Author3) = insertOrUseExistingData("00_Author3", .cboMetaData_00_Author(3), defTblMetaDataAuthor)
              
630           rs(def_00_AdditAuthors) = setDatabaseTextFieldDisplay(.txtMetaData_00_AdditionalAuthors.text) 'mnnh
              
640           rs(def_00_AuthorRole) = setDatabaseTextFieldNews(.txtMetaData_00_AuthorRole.text, 0)

650           rs(def_00_FirstDay) = NormalToUnix(.dtpMetaData_00_FirstDay.value, "saveThisSound")
660           rs(def_00_LastDay) = NormalToUnix(.dtpMetaData_00_LastDay.value, "saveThisSound")
670           rs(def_00_DayOfDeletion) = NormalToUnix(.dtpMetaData_00_DayOfDeletion.value, "saveThisSound")
              
680           rs(def_00_FileLength) = 0
690           rs(def_00_IsTaken) = 0
700           rs(def_00_NewMediaGroup) = 0
710           rs(def_00_NewMediaStatus) = 0
              rs(def_00_HasBeenModified) = 0

              ' 01_contents
720           rs(def_01_Text) = setDatabaseTextFieldNews(.rtfMetaData_01_Text.text, 0)
730           rs(def_01_ShortInfo) = setDatabaseTextFieldNews_ExceptPlus(.txtMetaData_01_ShortInfo, 0)
              
740           rs(def_01_Description) = setDatabaseTextFieldNews(.rtfMetaData_01_Description.text, 0)
750           rs(def_01_Genre) = checkLongNumeric(getDataCBO_ID(.cboMetaData_01_Genre))
760           rs(def_01_KeyWords) = setDatabaseTextFieldNews(.txtMetaData_01_KeyWords.text, 0)

              ' 02_msm
770           rs(def_02_Contributor) = checkLongNumeric(getDataCBO_ID(.cboMetaData_02_Contributor))
              'Public Const def_02_ContributorData As String = "md_02_ContributorData"
780           rs(def_02_ContributorRole) = setDatabaseTextFieldNews(.txtMetaData_02_ContributorRole.text, 0)
790           rs(def_02_Cast) = setDatabaseTextFieldNews(.rtfMetaData_02_Cast.text, 0)
              
800           rs(def_00_Editor1) = checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Editor(1)))
810           rs(def_00_Editor2) = checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Editor(2)))

             
              ' create record
820           If metaDataAddNew = True Then
830               rs(def_03_RecordDate) = NormalToUnix(Now, "saveThisSound")
840               rs(def_03_RecordComputer) = setDatabaseTextFieldNews(defComputerName, 0)
850               rs(def_03_RecordMode) = setDatabaseTextFieldNews(metaDataCreationModeIs, 39)
860               rs(def_03_RecordUser) = currentUserID
870           End If

              ' modify record
880           rs(def_03_RecordModifyDate) = NormalToUnix(Now, "saveThisSound")
890           rs(def_03_RecordModifyComputer) = setDatabaseTextFieldNews(defComputerName, 0)
900           rs(def_03_RecordModifyMode) = setDatabaseTextFieldNews(metaDataCreationModeIs, 39)
910           rs(def_03_RecordModifyUser) = currentUserID
              
              ' Create data
              ' detect, if first
920           If Len(Trim(.txtMetaData_03_DataCreationComputer.text)) = 0 Then
930               rs(def_03_DataCreationDate) = NormalToUnix(Now, "saveThisSound")
940               rs(def_03_DataCreationComputer) = setDatabaseTextFieldNews(defComputerName, 0)
950               rs(def_03_DataCreationMode) = setDatabaseTextFieldNews(metaDataCreationModeIs, 39) '"News: MAM adatok módosítása"
960               rs(def_03_DataCreationUser) = currentUserID
970           End If

              ' modify data
980           rs(def_03_DataModifyDate) = NormalToUnix(Now, "saveThisSound")
990           rs(def_03_DataModifyComputer) = setDatabaseTextFieldNews(defComputerName, 0)
1000          rs(def_03_DataModifyMode) = setDatabaseTextFieldNews(metaDataCreationModeIs, 39) ''"News: MAM adatok módosítása"
1010          rs(def_03_DataModifyUser) = currentUserID

1020          rs(def_03_ValidityDate) = NormalToUnix(.dtpMetaData_03_ValidityDate.value, "saveThisSound")
1030          rs(def_03_CopyrightExpirationDate) = NormalToUnix(.dtpMetaData_03_CopyrightExpirationDate.value)
              
1040          rs(def_03_Source) = checkLongNumeric(getDataCBO_ID(.cboMetaData_03_Source))
1050          rs(def_03_SourceHolder) = checkLongNumeric(getDataCBO_ID(.cboMetaData_03_SourceHolder))

1060          rs(def_03_MFNID) = setDatabaseTextFieldNews(.txtMetaData_03_MFNID.text, 0)
              
               
1070          rs(def_03_Quality) = checkLongNumeric(getDataCBO_ID(.cboMetaData_03_Quality))
1080          rs(def_03_ArchiveRecorder) = checkLongNumeric(getDataCBO_ID(.cboMetaData_03_ArchiveRecorder))
1090          rs(def_03_Reviewer) = checkLongNumeric(getDataCBO_ID(.cboMetaData_03_Reviewer))

              ' 04_ontheair
1100          rs(def_04_OnAirFirstDate) = NormalToUnix(.dtpMetaData_04_OnAirFirstDate.value, "saveThisSound")
1110          rs(def_04_OnAirFirstTime) = " " '.txtMetaData_04_OnAirFirstTime.text
1120          rs(def_04_OnAirFirstRadio) = checkLongNumeric(getDataCBO_ID(.cboMetaData_04_OnAirFirstRadio))
1130          rs(def_04_OnAirLastDate) = NormalToUnix(.dtpMetaData_04_OnAirLastDate.value, "saveThisSound")
1140          rs(def_04_OnAirLastTime) = " " '.txtMetaData_04_OnAirLastTime.text
1150          rs(def_04_OnAirLastRadio) = checkLongNumeric(getDataCBO_ID(.cboMetaData_04_OnAirLastRadio))
1160          rs(def_04_OnAirFurtherDate) = NormalToUnix(.dtpMetaData_04_OnAirFurtherDate.value, "saveThisSound")
1170          rs(def_04_OnAirFurtherTime) = " " '.txtMetaData_04_OnAirFurtherTime.text
1180          rs(def_04_OnAirFurtherRadio) = checkLongNumeric(getDataCBO_ID(.cboMetaData_04_OnAirFurtherRadio))

              ' 05_contact
1190          rs(def_05_ContactType) = checkLongNumeric(getDataCBO_ID(.cboMetaData_05_ContactType))
1200          rs(def_05_OriginPlace) = checkLongNumeric(getDataCBO_ID(.cboMetaData_05_OriginPlace))
1210          rs(def_05_OriginTime) = checkLongNumeric(getDataCBO_ID(.cboMetaData_05_OriginTime))
1220          rs(def_05_Rights) = checkLongNumeric(getDataCBO_ID(.cboMetaData_05_Rights))
1230          rs(def_05_PermissionInternal) = checkLongNumeric(getDataCBO_ID(.cboMetaData_05_PermissionInternal))
1240          rs(def_05_PermissionExternal) = checkLongNumeric(getDataCBO_ID(.cboMetaData_05_PermissionExternal))

              ' 06_remark
1250          rs(def_06_JobNumber) = setDatabaseTextFieldNews(.txtMetaData_06_JobNumber.text, 0)
1260          rs(def_06_AdditionalInformation) = setDatabaseTextFieldNews(.rtfMetaData_06_AdditionalInformation.text, 0)
1270          rs(def_06_EventsLog) = " "
              
              
              
              
              
              
              ' 07_songs specific
1280          If metaDataFlagIs = "D" Then
                  
1290              rs(def_07_HighCat) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_HighCat))
                  
1300              rs(def_07_Fit) = checkNumeric(getDataCBO_ID(.cboMetaData_07_Fit))
                  
                  
1310              rs(def_07_Tempo) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_Tempo))
                  
1320              rs(def_07_Bpm) = checkNumeric(.txtMetaData_07_Bpm.text)
                  
                  
1330              rs(def_07_OpeningMode) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_StartingMode))
1340              rs(def_07_ClosingMode) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_EndingMode))
1350          End If
              
              ' 07_songs and jingles specific
1360          If metaDataFlagIs = "D" Or metaDataFlagIs = "S" Then
1370              rs(def_07_Intro1) = checkLongNumeric(.txtMetaData_07_Intro1.Tag)
1380              rs(def_07_NextCue) = checkLongNumeric(.txtMetaData_07_NextCue.Tag)
1390              rs(def_07_FadeCue) = checkLongNumeric(.txtMetaData_07_FadeCue.Tag)
              
1400              rs(def_07_StartTempo) = checkNumeric(.txtMetaData_07_JingleStartTempo.text)
1410              rs(def_07_EndTempo) = checkNumeric(.txtMetaData_07_JingleEndTempo.text)
                  
                  'if len
1420              rs(def_07_FilterCommand) = createSoundFilterCommand
1430          End If
              
              ' obviously modified if any value here
1440          If checkLongNumeric(.txtMetaData_07_TotalLength.Tag) > 0 Then
1450              rs(def_00_MSLength) = checkLongNumeric(.txtMetaData_07_TotalLength.Tag)
1460          End If
              
1470          rs(def_00_Volume) = checkLongNumeric(.txtMetaData_07_Volume.Tag)

              
              ' 07_songs specific
1480          If metaDataFlagIs = "D" Then
1490              rs(def_07_StartCue) = checkLongNumeric(.txtMetaData_07_StartCue.Tag)
1500              rs(def_07_EndCue) = checkLongNumeric(.txtMetaData_07_EndCue.Tag)
1510              rs(def_07_LoopStart) = checkLongNumeric(.txtMetaData_07_LoopStart.Tag)
1520              rs(def_07_LoopEnd) = checkLongNumeric(.txtMetaData_07_LoopEnd.Tag)
1530              rs(def_07_HookStart) = checkLongNumeric(.txtMetaData_07_HookStart.Tag)
1540              rs(def_07_HookEnd) = checkLongNumeric(.txtMetaData_07_HookEnd.Tag)
                  
1550              rs(def_07_NotInList).value = getCheckBoxValueInverse(.chkMetaData_07_SongIsVisible)
1560              rs(def_07_NoPlay).value = getCheckBoxValueInverse(.chkMetaData_07_SongIsActing)
1570          End If
              
1580          If metaDataFlagIs = "S" Then
1590              rs(def_07_InAutomatic) = getCheckBoxValue(.chkMetaData_07_SongIsActing) 'Changed from JingleIsActing, because there was a problem with visibility.
1600          End If
               
              ' 07_songs specific not yet used
1610          If metaDataFlagIs = "D" Then
1620              rs(def_07_FadeIn1) = 0
1630              rs(def_07_FadeIn2) = 0
1640              rs(def_07_Intro2) = 0
1650              rs(def_07_Intro3) = 0
1660              rs(def_07_Intro4) = 0
1670              rs(def_07_Extro) = 0
1680              rs(def_07_Era) = 0
1690              rs(def_07_Mood) = 0
1700              rs(def_07_Texture) = 0
1710              rs(def_07_CanOpen) = 0
1720              rs(def_07_FTimeMin) = 0
1730              rs(def_07_FTimeMax) = 0
1740              rs(def_07_RotValue) = 0
1750              rs(def_07_SeTempo) = " "
1760              rs(def_07_Appr) = 0
1770              rs(def_07_WebID) = 0
                  
1780              rs(def_07_PowerIntroID) = 0
1790              rs(def_07_PowerIntroPos) = 0
1800              rs(def_07_PowerIntroDuck) = 0
1810              rs(def_07_PowerIntroTitle) = " "
1820          End If
              
              
              
              ' 08_commercials specific
1830          If metaDataFlagIs = "R" Then
1840              rs(def_08_VoiceCommand) = " "
1850          End If
         
1860          rs.Update
              
1870          If metaDataAddNew = True Then recordID = rs(def_00_ID)
1880          saveThisSound = recordID
              
1890          rs.close
1900          Set rs = Nothing
              
1910          If metaDataAddNew = True Then
1920              AppLogWrite 3, metaDataLogObjectID, 11, .txtMetaData_00_Title(0).text, "ID: " & recordID, 0, 0, ""
1930          Else
1940              AppLogWrite 3, metaDataLogObjectID, 12, .txtMetaData_00_Title(0).text, "ID: " & ID, 0, 0, ""
1950          End If
              
              
1960          Select Case metaDataFlagIs
                  Case "D"
1970                  Call WriteDatabaseUpdated("songs")
1980                  setExtIDArray_Songs
                      
1990                  Refresh_Database 0, True
2000              Case "S"
2010                  Call WriteDatabaseUpdated("jingles")
2020                  setExtIDArray_Jingles
                      
2030                  Refresh_Database 2, True
2040              Case "V"
2050                  Call WriteDatabaseUpdated("voices")
2060                  Refresh_Database 4, True
                      
2070              Case "R"
2080                  If FormCount("frm42Commercials") <> 0 Then
2090                      If AdSoundAddNew = True Then
2100                          Call .addSoundCallerForm.performFileAddedFromMetaData(recordID, .txtMetaData_00_Title(0).text, checkLongNumeric(.txtMetaData_07_TotalLength.Tag))
2110                      Else
2120                          Call .addSoundCallerForm.cmdUpdateList_Click(1)
2130                      End If
2140                  End If
2150          End Select
          
2160      End With

2170  Exit Function
ErrorHandler:
2180      Call ErrorLogWrite("ERR", "saveThisSound: " & Err.Number & "  " & Err.Description & " " & Erl)
2190      Set rs = Nothing
2200      CloseConnection "songs", False
End Function

Private Function getClassificationValue() As Integer
On Error GoTo ErrorHandler
    
    Dim result As Integer
    
    With frm42MetaData
        Select Case True
            Case .optClassification(0)
                result = 0
            Case .optClassification(1)
                result = 1
            Case .optClassification(2)
                result = 2
        End Select
    End With
    
    getClassificationValue = result

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getClassificationValue: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function getOriginValue() As Integer
On Error GoTo ErrorHandler
    
    Dim result As Integer
    
    With frm42MetaData
        Select Case True
            Case .optOrigin(0)
                result = 0
            Case .optOrigin(1)
                result = 1
        End Select
    End With
    
    getOriginValue = result

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getOriginValue: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function getMttvValue() As Integer
On Error GoTo ErrorHandler
    
    Dim result As Integer
    
    With frm42MetaData
        Select Case True
            Case .optMttv(0)
                result = 0
            Case .optMttv(1)
                result = 1
        End Select
    End With
    
    getMttvValue = result

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getMttvValue: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function getMttvValueCLX() As Integer
On Error GoTo ErrorHandler
    
    Dim result As Integer
    
    With frm42MetaData
        Select Case True
            Case .optMttvCLX(0)
                result = 0
            Case .optMttvCLX(1)
                result = 1
        End Select
    End With
    
    getMttvValueCLX = result

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getMttvValueCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function getOwnProductionValue() As Integer
On Error GoTo ErrorHandler
    
    Dim result As Integer
    
    With frm42MetaData
        Select Case True
            Case .optOwnProduction(0)
                result = 0
            Case .optOwnProduction(1)
                result = 1
        End Select
    End With
    
    getOwnProductionValue = result

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getOwnProductionValue: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function getOwnProductionValueCLX() As Integer
On Error GoTo ErrorHandler
    
    Dim result As Integer
    
    With frm42MetaData
        Select Case True
            Case .optOwnProductionCLX(0)
                result = 0
            Case .optOwnProductionCLX(1)
                result = 1
        End Select
    End With
    
    getOwnProductionValueCLX = result

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getOwnProductionValueCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function setCollabCommand() As String
On Error GoTo ErrorHandler
    
    Dim collab1 As String
    Dim collab2 As String
    
    With frm42MetaData
        ' correct collab order
        collab1 = Trim(.cboCollab(0).text)
        collab2 = Trim(.cboCollab(1).text)
    End With
    
    If Len(collab1) = 0 Then
        If Len(collab2) > 0 Then
            collab1 = collab2
            collab2 = ""
        End If
    End If
    
    setCollabCommand = collab1 & "~" & collab2
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCollabCommand: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function setCollabCommandFromCollabStrings(collab1 As String, collab2 As String) As String
On Error GoTo ErrorHandler
     
    If Len(collab1) = 0 Then
        If Len(collab2) > 0 Then
            collab1 = collab2
            collab2 = ""
        End If
    End If
    
    setCollabCommandFromCollabStrings = collab1 & "~" & collab2
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCollabCommandFromCollabStrings: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function insertOrUseExistingData(fieldIs As String, cbo As DataCombo, selTable As String) As Long
On Error GoTo ErrorHandler
    
    Dim resultID As Long
    
    With frm42MetaData
        If checkIsNotDefined(fieldIs, cbo.text) = False Then
            If checkExistMent_DataCBO(cbo, "TIF", Trim(cbo.text)) = False Then
                resultID = AddNewMetaDataSongData("", selTable, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, cbo.text)
                 
                Select Case fieldIs
                    Case "00_Performer1"
                        fillDataCombo_Songs .cboMetaData_00_Performer(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Performer(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Performer(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Performer(1), resultID
                
                    Case "00_Performer2"
                        fillDataCombo_Songs .cboMetaData_00_Performer(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Performer(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Performer(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Performer(2), resultID
    
                    Case "00_Performer3"
                        fillDataCombo_Songs .cboMetaData_00_Performer(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Performer(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Performer(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Performer(3), resultID
                    
                    Case "00_Author1"
                        fillDataCombo_Songs .cboMetaData_00_Author(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Author(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Author(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Author(1), resultID
                        
                    Case "00_Author2"
                        fillDataCombo_Songs .cboMetaData_00_Author(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Author(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Author(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Author(2), resultID
    
                    Case "00_Author3"
                        fillDataCombo_Songs .cboMetaData_00_Author(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Author(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        fillDataCombo_Songs .cboMetaData_00_Author(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Author(3), resultID
                    
                    Case "00_Album"
                        fillDataCombo_Songs .cboMetaData_00_Album, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataMedia & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Album, resultID
                        
                    Case "00_Publisher"
                        fillDataCombo_Songs .cboMetaData_00_Publisher, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPublisher & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        
                        
                        SelectItemDataInDBCombo .cboMetaData_00_Publisher, resultID
                    
                    Case "00_Language"
                        fillDataCombo_Songs .cboMetaData_00_Language, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataLanguage & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                        SelectItemDataInDBCombo .cboMetaData_00_Language, resultID
                 End Select
                
            Else
                resultID = getDataCBO_ID(cbo)
            End If
        Else
            resultID = 0
        End If
    End With
    
    insertOrUseExistingData = resultID

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "insertOrUseExistingData: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function checkIsNotDefined(callerIS As String, checkValue As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim inData As String
    
    inData = Trim(checkValue)
     
    Select Case inData
        Case sysCaptions_common_expression(6)
            checkIsNotDefined = True
        Case ""
            checkIsNotDefined = True
        Case "Nincs adat"
            checkIsNotDefined = True
        Case "<not defined>"
            checkIsNotDefined = True
        Case "<nincs adat>"
            checkIsNotDefined = True
        Case Else
            If Left$(inData, 1) = "<" Then
                checkIsNotDefined = True
            ElseIf Right$(inData, 1) = ">" Then
                checkIsNotDefined = True
            Else
                checkIsNotDefined = False
            End If
     End Select
     
     'Debug.Print callerIS & " " & checkValue & " checkIsNotDefined: " & checkIsNotDefined
    
Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "checkIsNotDefined: " & Err.Number & "  " & Err.Description)
End Function


Public Sub openThisCLX(ID As Long)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim thisTitle As String
    Dim query As String
    
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    query = "select * from " & defTblCLXCompositions & " WHERE " & defCLXCompID & " = " & ID
    
    rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If rs.RecordCount = 0 Then
        rs.close
        Set rs = Nothing
        Exit Sub
    End If
    
    With frm42MetaData
        .Visible = True
        DoEvents
        .ZOrder 0
        
        ' caption
        thisTitle = setDatabaseTextFieldSingleLineDisplay("" & rs(defCLXCompTitle))
        
        .Caption = thisTitle
        .lblMetaDataTitle.Caption = " " & thisTitle
        
        .lblMetaDataID.Tag = ID
        
        .lblMetaDataCreatedUpdated(0).Caption = ""
        .lblMetaDataCreatedUpdated(1).Caption = ""
        
        .txtMetaData_07_CLX_Title.text = thisTitle
        
        .txtMetaData_07_CLX_ReferenceLength.text = GetShortTime(rs(defCLXCompReferenceLength) / 1000)
        
        SelectItemDataInDBCombo .cboMetaData_07_OwnerRadio_CLX, getAvailableElementLong(clxGroupRadioIDArray, rs(defCLXCompGroupID))
        SelectItemDataInDBCombo .cboMetaData_07_MainGroup_CLX, rs(defCLXCompGroupID)
        .txtMetaData_07_MainGroup_CLX.text = .cboMetaData_07_MainGroup_CLX.text
        
        .txtMetaData_07_CLX(0).Tag = rs(defCLXCompBeginningID1)
        .txtMetaData_07_CLX(1).Tag = rs(defCLXCompUnderlayID)
        .txtMetaData_07_CLX(3).Tag = rs(defCLXCompBreakID)
        .txtMetaData_07_CLX(4).Tag = rs(defCLXCompEndingID1)
        
        If .txtMetaData_07_CLX(0).Tag > 0 Then
            .btnMetaData_07_CLXListen(0).Enabled = True
            .btnMetaData_07_CLXDelete(0).Enabled = True
        Else
            .btnMetaData_07_CLXListen(0).Enabled = False
            .btnMetaData_07_CLXDelete(0).Enabled = False
        End If
        
        If .txtMetaData_07_CLX(1).Tag > 0 Then
            .btnMetaData_07_CLXListen(1).Enabled = True
            .btnMetaData_07_CLXDelete(1).Enabled = True
        Else
            .btnMetaData_07_CLXListen(1).Enabled = False
            .btnMetaData_07_CLXDelete(1).Enabled = False
        End If
        
        If .txtMetaData_07_CLX(3).Tag > 0 Then
            .btnMetaData_07_CLXListen(3).Enabled = True
            .btnMetaData_07_CLXDelete(3).Enabled = True
        Else
            .btnMetaData_07_CLXListen(3).Enabled = False
            .btnMetaData_07_CLXDelete(3).Enabled = False
        End If
        
        If .txtMetaData_07_CLX(4).Tag > 0 Then
            .btnMetaData_07_CLXListen(4).Enabled = True
            .btnMetaData_07_CLXDelete(4).Enabled = True
        Else
            .btnMetaData_07_CLXListen(4).Enabled = False
            .btnMetaData_07_CLXDelete(4).Enabled = False
        End If
        
        .txtMetaData_07_CLX(0).text = setDatabaseTextFieldDisplay("" & rs(defCLXCompBeginningTitle1))
        .txtMetaData_07_CLX(1).text = setDatabaseTextFieldDisplay("" & rs(defCLXCompUnderlayTitle))
        .txtMetaData_07_CLX(3).text = setDatabaseTextFieldDisplay("" & rs(defCLXCompBreakTitle))
        .txtMetaData_07_CLX(4).text = setDatabaseTextFieldDisplay("" & rs(defCLXCompEndingTitle1))
        
        .updCLXUnderVol.value = rs(defCLXCompUnderlayVolume)
        
        SelectItemDataInDBCombo .cbo_00_Ages_CLX, rs(defCLXCompAges)
        
        .optMttvCLX(rs(defCLXMttv)).value = True
        SelectItemDataInDBCombo .cboMetaData_00_PublicService_CLX, rs(defCLXPublicService)
        
        .optOwnProductionCLX(rs(defClxOwnProduction)).value = True
        SelectItemDataInDBCombo .cboMetaData_00_ProgramType_CLX, rs(defClxProgramType)
    
    End With
    
    rs.close
    Set rs = Nothing
    
    AppLogWrite 3, metaDataLogObjectID, 10, thisTitle, "ID: " & ID, 0, 0, ""
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openThisCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub


Public Function saveThisCLX(ID As Long) As Long
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim recordID As Long

    ' check frm42NETDatabase.conSQLstructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    
    If metaDataAddNew = True Then
        rs.CursorLocation = adUseServer
        rs.Open defTblCLXCompositions, frm42NETDatabase.conSQLStructures, adOpenKeyset, adLockOptimistic, adCmdTable
        rs.AddNew
    Else
        rs.CursorLocation = adUseServer
        rs.Open "select * from " & defTblCLXCompositions & " WHERE " & defCLXCompID & "=" & ID, frm42NETDatabase.conSQLStructures, adOpenDynamic, adLockOptimistic
    End If
    
    With frm42MetaData
        rs(defCLXCompTitle) = setDatabaseTextFieldNews(.txtMetaData_07_CLX_Title.text, 55)
        rs(defCLXCompReferenceLength) = ShortTimeToMS(.txtMetaData_07_CLX_ReferenceLength.text)
        
        rs(defCLXCompGroupID) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup_CLX))
        rs(defCLXCompGroupTitle) = .cboMetaData_07_MainGroup_CLX.text
        rs(defCLXCompBeginningID1) = checkLongNumeric(.txtMetaData_07_CLX(0).Tag)
        rs(defCLXCompBeginningID2) = 0
        rs(defCLXCompEndingID1) = checkLongNumeric(.txtMetaData_07_CLX(4).Tag)
        rs(defCLXCompEndingID2) = 0
        rs(defCLXCompUnderlayID) = checkLongNumeric(.txtMetaData_07_CLX(1).Tag)
        rs(defCLXCompBreakID) = checkLongNumeric(.txtMetaData_07_CLX(3).Tag)
        
        rs(defCLXCompBeginningTitle1) = setDatabaseTextFieldNews(.txtMetaData_07_CLX(0).text, 55)
        rs(defCLXCompBeginningTitle2) = " "
        rs(defCLXCompEndingTitle1) = setDatabaseTextFieldNews(.txtMetaData_07_CLX(4).text, 55)
        rs(defCLXCompEndingTitle2) = " "
        rs(defCLXCompUnderlayTitle) = setDatabaseTextFieldNews(.txtMetaData_07_CLX(1).text, 55)
        rs(defCLXCompBreakTitle) = setDatabaseTextFieldNews(.txtMetaData_07_CLX(3).text, 55)
        rs(defCLXCompUnderlayVolume) = .updCLXUnderVol.value
        rs(defCLXCompOwnRadio) = checkLongNumeric(getDataCBO_ID(.cboMetaData_07_OwnerRadio_CLX))
        rs(defCLXCompCode) = " "
        
        rs(defCLXCompAges) = checkNumeric(getDataCBO_ID(.cbo_00_Ages_CLX))
        
        rs(defCLXMttv) = getMttvValueCLX 'mnnh
        rs(defCLXPublicService) = checkNumeric(getDataCBO_ID(.cboMetaData_00_PublicService_CLX))
        rs(defClxOwnProduction) = getOwnProductionValueCLX 'mnnh
        rs(defClxProgramType) = checkNumeric(getDataCBO_ID(.cboMetaData_00_ProgramType_CLX))
        rs(defCLXCommunityMediaServiceType) = 0
   
        rs.Update
        If metaDataAddNew = True Then recordID = rs(defCLXCompID)
        saveThisCLX = recordID
        
        rs.close
        Set rs = Nothing
        
        Call WriteDatabaseUpdated("clx")
        
        If metaDataAddNew = True Then
            AppLogWrite 3, metaDataLogObjectID, 11, .txtMetaData_07_CLX_Title.text, "ID: " & recordID, 0, 0, ""
        Else
            AppLogWrite 3, metaDataLogObjectID, 12, .txtMetaData_07_CLX_Title.text, "ID: " & ID, 0, 0, ""
        End If
        
        Refresh_Database 3, True
    End With
    

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "saveThisCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Function

Public Function jinglesQuery_ForCLX()
    Dim query As String
        query = "select " & def_00_Title & " AS TIF, " _
                           & def_00_Title & " As fkLength, " _
                           & def_00_MSLength & ", " _
                           & def_00_ID & " AS sID, " _
                           & def_03_RecordModifyDate & ", " _
                           & def_00_Title & " AS fakeselection " _
                           & " From " & defTblJingle _
                           & " WHERE " & def_00_ID & " > 0" _
                           & " AND " & def_07_InAutomatic & " = 1" _
                           & " ORDER BY " & def_03_RecordModifyDate & " DESC"
                           
    jinglesQuery_ForCLX = query
  
End Function

Public Sub fillJinglesForCLX()
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim lCol As Integer
    
    Dim where As Long
    
    With frm42MetaData
        .flxJinglesForCLXOriginal.Redraw = False
        .flxJinglesForCLX.Redraw = False
          
        With .flxJinglesForCLXOriginal
            .Redraw = False
            where = frm42MetaData.flxJinglesForCLX.Rows
            For lRow = 1 To .Rows - 1
                frm42MetaData.flxJinglesForCLX.AddItem "", where
                
                For lCol = 0 To .Cols - 1
                    frm42MetaData.flxJinglesForCLX.TextMatrix(where, lCol) = .TextMatrix(lRow, lCol)
                Next lCol
                
                frm42MetaData.flxJinglesForCLX.Row = where
                
                frm42MetaData.flxJinglesForCLX.TextMatrix(where, 0) = Replace(frm42MetaData.flxJinglesForCLX.TextMatrix(where, 0), "chr(39)", "'")
                frm42MetaData.flxJinglesForCLX.Col = 0
                frm42MetaData.flxJinglesForCLX.CellAlignment = flexAlignLeftCenter
                
                frm42MetaData.flxJinglesForCLX.TextMatrix(where, 1) = GetShortTime(checkLongNumeric(frm42MetaData.flxJinglesForCLX.TextMatrix(where, 2)) / 1000)
                frm42MetaData.flxJinglesForCLX.Col = 1
                frm42MetaData.flxJinglesForCLX.CellAlignment = flexAlignLeftCenter
            Next lRow
            .Redraw = True
        End With
        If .flxJinglesForCLX.Rows > 1 Then .flxJinglesForCLX.RemoveItem 1
        .flxJinglesForCLX.Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillJinglesForCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
    frm42MetaData.flxJinglesForCLX.Redraw = True
    frm42MetaData.flxJinglesForCLXOriginal.Redraw = True
End Sub

Private Sub DataGetJinglesForCLX()
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    
    With frm42MetaData
        jingleFlexInitForCLX
        setFlexRecordset_Main "DataGetJinglesForCLX", jinglesQuery_ForCLX, .flxJinglesForCLXOriginal
        JingleSetHeaderForCLX
        
        'with
        
        With .flxJinglesForCLX
            .Redraw = False
            fillJinglesForCLX
            
            
            For lRow = 1 To .Rows - 1
                .TextMatrix(lRow, 0) = Replace(.TextMatrix(lRow, 0), "chr(39)", "'")
                .TextMatrix(lRow, 1) = GetShortTime(checkLongNumeric(.TextMatrix(lRow, 2)) / 1000)
                '.TextMatrix(lRow, 4) = UnixToNormal(checkLongNumeric(.TextMatrix(lRow, 4)))
            Next lRow
            .Redraw = True
            .Visible = True
        End With
        
        .txtJingleSearch.Visible = True
    End With
    
    resizeJinglesForCLXFlex
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetJinglesForCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
    frm42MetaData.flxJinglesForCLX.Redraw = True
End Sub

Private Sub jingleFlexInitForCLX()
On Error GoTo ErrorHandler
    
    Dim lCol As Integer
    
    With frm42MetaData.flxJinglesForCLX
        .Clear
        .Rows = 2
        .Cols = 6
        
        .FixedRows = 1
        .FixedCols = 0
        
        ' Column headings.
        .TextMatrix(0, 0) = sysCaptions_common_browser(22)
        .TextMatrix(0, 1) = sysCaptions_common_browser(5)
        
        For lCol = 0 To .Cols - 1
            .ColWidth(lCol) = 0
        Next lCol
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "jingleFlexInitForCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub resizeJinglesForCLXFlex()
On Error GoTo ErrorHandler
    
    Dim maxWidth As Single
    
    With frm42MetaData
        maxWidth = .fraCategorySettings(2).Width - 10000
        .txtJingleSearch.Width = maxWidth
        With .flxJinglesForCLX
            .Width = maxWidth
            .ColWidth(1) = 600 * fontSizeWidthCoeff
            .ColWidth(2) = 0
            .ColWidth(3) = 0
            .ColWidth(4) = 0
            .ColWidth(0) = .Width - (.ColWidth(1) + 260)
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeJinglesForCLXFlex: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub JingleSetHeaderForCLX()
On Error GoTo ErrorHandler
    
    Dim sRow As Long
    
    With frm42MetaData.flxJinglesForCLX
        .TextMatrix(0, 0) = sysCaptions_common_browser(22)
        .TextMatrix(0, 1) = sysCaptions_common_browser(5)
        .TextMatrix(0, 4) = sysCaptions_common_metadata(25)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "JingleSetHeaderForCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub
