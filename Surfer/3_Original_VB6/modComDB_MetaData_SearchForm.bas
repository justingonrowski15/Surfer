Attribute VB_Name = "modComDB_MetaData_SearchForm"
Option Explicit

Public metaDataSearchFlagIs As String
Public metaDatSearchQuery(0 To 4) As String


Public Sub markSearchFormFlag(selectedFlag As String)
On Error GoTo ErrorHandler
    
    With frm42MetaDataSearchForm
        
        .btnSearchFlagButton(0).backColor = &H404040
        .btnSearchFlagButton(1).backColor = &H404040
        .btnSearchFlagButton(2).backColor = &H404040
        .btnSearchFlagButton(3).backColor = &H404040
        
        .btnSearchFlagButton(0).TextColor = &HFFFFFF
        .btnSearchFlagButton(1).TextColor = &HFFFFFF
        .btnSearchFlagButton(2).TextColor = &HFFFFFF
        .btnSearchFlagButton(3).TextColor = &HFFFFFF
        
    
        Select Case selectedFlag
            Case "D"
                .btnSearchFlagButton(0).backColor = &HFF&
            Case "S"
                .btnSearchFlagButton(1).backColor = &HFFFF&
                .btnSearchFlagButton(1).TextColor = vbBlack
            Case "C"
                .btnSearchFlagButton(2).backColor = &HFFC0FF
            Case "V"
                .btnSearchFlagButton(3).backColor = &HFF00&
                .btnSearchFlagButton(3).TextColor = vbBlack
        End Select
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "markSearchFormFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setMetaDataSearchLayoutByFlag(selectedFlag As String)
On Error GoTo ErrorHandler
    
    With frm42MetaDataSearchForm
        Select Case selectedFlag
            Case "D"
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(70) '"Kategória"
                .cboMetaData_07_MainGroup_Song.Visible = True: .chkMetaData_07_MainGroup_Song.Visible = True
                .cboMetaData_07_MainGroup_Jingle.Visible = False: .chkMetaData_07_MainGroup_Jingle.Visible = False
                .cboMetaData_07_MainGroup_CLX.Visible = False: .chkMetaData_07_MainGroup_CLX.Visible = False
                .cboMetaData_07_MainGroup_Voice.Visible = False: .chkMetaData_07_MainGroup_Voice.Visible = False
                
                .txtMetaData_00_AlternativeTitle.backColor = vbWhite: .chkMetaData_00_AlternativeTitle.Enabled = True
                .txtMetaData_00_Version.backColor = vbWhite: .chkMetaData_00_Version.Enabled = True
                .txtMetaData_00_ExtID.backColor = vbWhite: .chkMetaData_00_ExtID.Enabled = True
                .cboMetaData_00_Performer(1).backColor = vbWhite: .chkMetaData_00_Performer1.Enabled = True
                .cboMetaData_00_Performer(2).backColor = vbWhite: .chkMetaData_00_Performer2.Enabled = True
                .cboMetaData_00_Performer(3).backColor = vbWhite: .chkMetaData_00_Performer3.Enabled = True
                .cboMetaData_00_Role.backColor = vbWhite: .chkMetaData_00_Role.Enabled = True:
                .cboMetaData_00_Album.backColor = vbWhite: .chkMetaData_00_Album.Enabled = True
                .cboMetaData_07_HighCat.backColor = vbWhite: .chkMetaData_07_HighCat.Enabled = True
                .cboMetaData_07_Style.backColor = vbWhite: .chkMetaData_07_Style.Enabled = True
                .cboMetaData_07_Tempo.backColor = vbWhite: .chkMetaData_07_Tempo.Enabled = True
                .chkMetaData_07_SongIsVisible.Visible = True: .chkMetaData_07_SongIsVisible_CheckBox.Visible = True
                .chkMetaData_07_SongIsActing.Visible = True: .chkMetaData_07_SongIsActing_CheckBox.Visible = True
                .chkMetaData_07_JingleIsActing.Visible = False:  .chkMetaData_07_JingleIsActing_CheckBox.Visible = False
                
            Case "S"
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(70) '"Kategória"
                .cboMetaData_07_MainGroup_Song.Visible = False: .chkMetaData_07_MainGroup_Song.Visible = False
                .cboMetaData_07_MainGroup_Jingle.Visible = True: .chkMetaData_07_MainGroup_Jingle.Visible = True
                .cboMetaData_07_MainGroup_CLX.Visible = False: .chkMetaData_07_MainGroup_CLX.Visible = False
                .cboMetaData_07_MainGroup_Voice.Visible = False: .chkMetaData_07_MainGroup_Voice.Visible = False
                
                .txtMetaData_00_AlternativeTitle.backColor = &HC0C0C0: .chkMetaData_00_AlternativeTitle.Enabled = False
                .txtMetaData_00_Version.backColor = &HC0C0C0: .chkMetaData_00_Version.Enabled = False
                .txtMetaData_00_ExtID.backColor = vbWhite: .chkMetaData_00_ExtID.Enabled = True
                .cboMetaData_00_Performer(1).backColor = &HC0C0C0: .chkMetaData_00_Performer1.Enabled = False
                .cboMetaData_00_Performer(2).backColor = &HC0C0C0: .chkMetaData_00_Performer2.Enabled = False
                .cboMetaData_00_Performer(3).backColor = &HC0C0C0: .chkMetaData_00_Performer3.Enabled = False
                .cboMetaData_00_Role.backColor = &HC0C0C0: .chkMetaData_00_Role.Enabled = False:
                .cboMetaData_00_Album.backColor = &HC0C0C0: .chkMetaData_00_Album.Enabled = False
                .cboMetaData_07_HighCat.backColor = &HC0C0C0: .chkMetaData_07_HighCat.Enabled = False
                .cboMetaData_07_Style.backColor = &HC0C0C0: .chkMetaData_07_Style.Enabled = False
                .cboMetaData_07_Tempo.backColor = &HC0C0C0: .chkMetaData_07_Tempo.Enabled = False
                .chkMetaData_07_SongIsVisible.Visible = False: .chkMetaData_07_SongIsVisible_CheckBox.Visible = False
                .chkMetaData_07_SongIsActing.Visible = False: .chkMetaData_07_SongIsActing_CheckBox.Visible = False
                .chkMetaData_07_JingleIsActing.Visible = True:  .chkMetaData_07_JingleIsActing_CheckBox.Visible = True
                
            Case "C"
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(70) '"Kategória"
                .cboMetaData_07_MainGroup_Song.Visible = False: .chkMetaData_07_MainGroup_Song.Visible = False
                .cboMetaData_07_MainGroup_Jingle.Visible = False: .chkMetaData_07_MainGroup_Jingle.Visible = False
                .cboMetaData_07_MainGroup_CLX.Visible = True: .chkMetaData_07_MainGroup_CLX.Visible = True
                .cboMetaData_07_MainGroup_Voice.Visible = False: .chkMetaData_07_MainGroup_Voice.Visible = False
                
                .txtMetaData_00_AlternativeTitle.backColor = &HC0C0C0: .chkMetaData_00_AlternativeTitle.Enabled = False
                .txtMetaData_00_Version.backColor = &HC0C0C0: .chkMetaData_00_Version.Enabled = False
                .txtMetaData_00_ExtID.backColor = &HC0C0C0: .chkMetaData_00_ExtID.Enabled = False
                .cboMetaData_00_Performer(1).backColor = &HC0C0C0: .chkMetaData_00_Performer1.Enabled = False
                .cboMetaData_00_Performer(2).backColor = &HC0C0C0: .chkMetaData_00_Performer2.Enabled = False
                .cboMetaData_00_Performer(3).backColor = &HC0C0C0: .chkMetaData_00_Performer3.Enabled = False
                .cboMetaData_00_Role.backColor = &HC0C0C0: .chkMetaData_00_Role.Enabled = False:
                .cboMetaData_00_Album.backColor = &HC0C0C0: .chkMetaData_00_Album.Enabled = False
                .cboMetaData_07_HighCat.backColor = &HC0C0C0: .chkMetaData_07_HighCat.Enabled = False
                .cboMetaData_07_Style.backColor = &HC0C0C0: .chkMetaData_07_Style.Enabled = False
                .cboMetaData_07_Tempo.backColor = &HC0C0C0: .chkMetaData_07_Tempo.Enabled = False
                .chkMetaData_07_SongIsVisible.Visible = False: .chkMetaData_07_SongIsVisible_CheckBox.Visible = False
                .chkMetaData_07_SongIsActing.Visible = False: .chkMetaData_07_SongIsActing_CheckBox.Visible = False
                .chkMetaData_07_JingleIsActing.Visible = False:  .chkMetaData_07_JingleIsActing_CheckBox.Visible = False
                
            Case "V"
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(70) '"Kategória"
                .cboMetaData_07_MainGroup_Song.Visible = False: .chkMetaData_07_MainGroup_Song.Visible = False
                .cboMetaData_07_MainGroup_Jingle.Visible = False: .chkMetaData_07_MainGroup_Jingle.Visible = False
                .cboMetaData_07_MainGroup_CLX.Visible = False: .chkMetaData_07_MainGroup_CLX.Visible = False
                .cboMetaData_07_MainGroup_Voice.Visible = True: .chkMetaData_07_MainGroup_Voice.Visible = True
                
                .txtMetaData_00_AlternativeTitle.backColor = &HC0C0C0: .chkMetaData_00_AlternativeTitle.Enabled = False
                .txtMetaData_00_Version.backColor = &HC0C0C0: .chkMetaData_00_Version.Enabled = False
                .txtMetaData_00_ExtID.backColor = &HC0C0C0: .chkMetaData_00_ExtID.Enabled = False
                .cboMetaData_00_Performer(1).backColor = &HC0C0C0: .chkMetaData_00_Performer1.Enabled = False
                .cboMetaData_00_Performer(2).backColor = &HC0C0C0: .chkMetaData_00_Performer2.Enabled = False
                .cboMetaData_00_Performer(3).backColor = &HC0C0C0: .chkMetaData_00_Performer3.Enabled = False
                .cboMetaData_00_Role.backColor = &HC0C0C0: .chkMetaData_00_Role.Enabled = False:
                .cboMetaData_00_Album.backColor = &HC0C0C0: .chkMetaData_00_Album.Enabled = False
                .cboMetaData_07_HighCat.backColor = &HC0C0C0: .chkMetaData_07_HighCat.Enabled = False
                .cboMetaData_07_Style.backColor = &HC0C0C0: .chkMetaData_07_Style.Enabled = False
                .cboMetaData_07_Tempo.backColor = &HC0C0C0: .chkMetaData_07_Tempo.Enabled = False
                .chkMetaData_07_SongIsVisible.Visible = False: .chkMetaData_07_SongIsVisible_CheckBox.Visible = False
                .chkMetaData_07_SongIsActing.Visible = False: .chkMetaData_07_SongIsActing_CheckBox.Visible = False
                .chkMetaData_07_JingleIsActing.Visible = False:  .chkMetaData_07_JingleIsActing_CheckBox.Visible = False
        End Select
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataSearchLayoutByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub initMetaDataSearch_AtStart()
On Error GoTo ErrorHandler
    
    With frm42MetaDataSearchForm
        .cboMetaData_07_MainGroup_Song.Width = .cboMetaData_07_OwnerRadio.Width
        .cboMetaData_07_MainGroup_Jingle.Width = .cboMetaData_07_OwnerRadio.Width
        .cboMetaData_07_MainGroup_CLX.Width = .cboMetaData_07_OwnerRadio.Width
        .cboMetaData_07_MainGroup_Voice.Width = .cboMetaData_07_OwnerRadio.Width
        
        .chkMetaData_07_MainGroup_Song.Left = .chkMetaData_07_OwnerRadio.Left
        .chkMetaData_07_MainGroup_Jingle.Left = .chkMetaData_07_OwnerRadio.Left
        .chkMetaData_07_MainGroup_CLX.Left = .chkMetaData_07_OwnerRadio.Left
        .chkMetaData_07_MainGroup_Voice.Left = .chkMetaData_07_OwnerRadio.Left
        
        .chkMetaData_07_JingleIsActing.top = .chkMetaData_07_SongIsVisible.top
        .chkMetaData_07_JingleIsActing_CheckBox.top = .chkMetaData_07_SongIsVisible_CheckBox.top
    
        ' 00_basic
        'fillDataCombo_Songs .cboMetaData_00_TitleType, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataTitleType & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "titleType"
        fillDataCombo_Structure .cboMetaData_00_Editor1, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        
        
        fillDataCombo_Songs .cboMetaData_00_Performer(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "performer1"
        fillDataCombo_Songs .cboMetaData_00_Performer(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "performer2"
        fillDataCombo_Songs .cboMetaData_00_Performer(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "performer3"
       
        
        fillDataCombo_Songs .cboMetaData_00_Language, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataLanguage & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "language"
        
        fillDataCombo_Songs .cboMetaData_00_Album, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataMedia & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "album"
        
        
        fillDataCombo_Songs .cboMetaData_00_Publisher, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPublisher & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "publisher"

        fillDataCombo_Songs .cboMetaData_00_Author(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "author1"
        fillDataCombo_Songs .cboMetaData_00_Author(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "author2"
        fillDataCombo_Songs .cboMetaData_00_Author(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "author3"
        

        
        ' 01_contents
        fillDataCombo_Songs .cboMetaData_01_Genre, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataGenre & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "genre"
        
        ' 02_msm
        fillDataCombo_Songs .cboMetaData_02_Contributor, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataContributor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "contributor"
        
        ' 03_production
        fillDataCombo_Structure .cboMetaData_03_RecorderUser, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        fillDataCombo_Structure .cboMetaData_03_RecordModifyUser, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        fillDataCombo_Structure .cboMetaData_03_DataCreationUser, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        fillDataCombo_Structure .cboMetaData_03_DataModifyUser, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        
        
        
        fillDataCombo_Songs .cboMetaData_03_Source, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSource & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "source"
        fillDataCombo_Songs .cboMetaData_03_SourceHolder, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSourceHolder & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "SourceHolder"
        fillDataCombo_Songs .cboMetaData_03_Quality, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataQuality & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "Quality"
        
        fillDataCombo_Structure .cboMetaData_03_ArchiveRecorder, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        fillDataCombo_Structure .cboMetaData_03_Reviewer, "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
        
        ' 04_ontheair
        'fillDataCombo_Structure .cboMetaData_04_OnAirFirstRadio, "SELECT " & defRadioID & " AS IDF, " & defRadioTitle & " AS TIF FROM " & defTblRadios & " ORDER BY " & defRadioTitle & " ASC", "first radio radio title"
        'fillDataCombo_Structure .cboMetaData_04_OnAirLastRadio, "SELECT " & defRadioID & " AS IDF, " & defRadioTitle & " AS TIF FROM " & defTblRadios & " ORDER BY " & defRadioTitle & " ASC", "last radio radio title"
        'fillDataCombo_Structure .cboMetaData_04_OnAirFurtherRadio, "SELECT " & defRadioID & " AS IDF, " & defRadioTitle & " AS TIF FROM " & defTblRadios & " ORDER BY " & defRadioTitle & " ASC", "further radio radio title"
        
        ' 05_contact
        'fillDataCombo_Songs .cboMetaData_05_ContactType, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataContactType & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "ContactType"
        'fillDataCombo_Songs .cboMetaData_05_OriginPlace, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataOriginPlace & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "OriginPlace"
        'fillDataCombo_Songs .cboMetaData_05_OriginTime, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataOriginTime & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "OriginTime"
        'fillDataCombo_Songs .cboMetaData_05_Rights, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataRights & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "Rights"
        'fillDataCombo_Songs .cboMetaData_05_PermissionInternal, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPermissionInternal & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "PermissionInternal"
        'fillDataCombo_Songs .cboMetaData_05_PermissionExternal, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPermissionExternal & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "PermissionExternal"
        
        ' 07_songs
        fillDataCombo_Songs .cboMetaData_07_Style, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongStyle & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "style"
        fillDataCombo_Songs .cboMetaData_07_Tempo, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongTempo & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", "tempo"

        
        
        ' fill non database bound datacombos
        fillDataCombo_Structure_OwnerRadio .cboMetaData_07_OwnerRadio
        
        
        'fillDataCombo_Songs_CollabMode .cboCollab(0)
        'fillDataCombo_Songs_CollabMode .cboCollab(1)
        
        fillDataCombo_Songs_PerformerRole .cboMetaData_00_Role
        
        fillDataCombo_Songs_HighCat .cboMetaData_07_HighCat
        'fillDataCombo_Songs_Fit .cboMetaData_07_Fit
        
        'fillDataCombo_Songs_StartingMode .cboMetaData_07_StartingMode
        'fillDataCombo_Songs_endingMode .cboMetaData_07_EndingMode
        
        
        .dtpMetaData_03_RecordDateFrom.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_RecordDateTo.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_RecordModifyDateFrom.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_RecordModifyDateTo.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_DataCreationDateFrom.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_DataCreationDateTo.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_DataModifyDateFrom.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_DataModifyDateTo.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_ValidityDateFrom.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_ValidityDateTo.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_CopyrightExpirationDateFrom.value = FormatDateTime(Date, vbShortDate)
        .dtpMetaData_03_CopyrightExpirationDateTo.value = FormatDateTime(Date, vbShortDate)
        
        .asxMetaData_03_RecordDateFrom.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_RecordDateTo.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_RecordModifyDateFrom.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_RecordModifyDateTo.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_DataCreationDateFrom.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_DataCreationDateTo.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_DataModifyDateFrom.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_DataModifyDateTo.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_ValidityDateFrom.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_ValidityDateTo.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_CopyrightExpirationDateFrom.Caption = FormatDateTime(Date, vbShortDate)
        .asxMetaData_03_CopyrightExpirationDateTo.Caption = FormatDateTime(Date, vbShortDate)
        
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initMetaDataSearch_AtStart: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataSearchComponentsCaption()
On Error GoTo ErrorHandler
    
    With frm42MetaDataSearchForm
        .Caption = sysCaptions_common_metadata(46) ' Keresés
        .btnSearchNow.Caption = sysCaptions_common_metadata(47) ' Keres
        
        'top left
        .lblMetaData_07_Left(16).Caption = sysCaptions_common_metadata(69) ' "Rádió"
        .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(70) ' "Kategória"

        .lblMetaData_00_Left(0).Caption = sysCaptions_common_metadata(61) ' "Cím"
        .lblMetaData_00_Left(2).Caption = sysCaptions_common_metadata(63) ' "Alternatív cím"
        .lblMetaData_00_Left(3).Caption = sysCaptions_common_metadata(66) ' "Verzió"
        .lblMetaData_00_Left(13).Caption = sysCaptions_common_metadata(67) ' "Külsõ ID"
        .lblMetaData_00_Left(9).Caption = sysCaptions_common_metadata(85) ' "Idõtartam"

        .lblMetaData_01_Left(0).Caption = sysCaptions_common_metadata(115) ' "Szöveg"
        .lblMetaData_01_Right(1).Caption = sysCaptions_common_metadata(122) ' "Mûfaj"
        .lblMetaData_01_Right(2).Caption = sysCaptions_common_metadata(123) ' "Tárgyszavak"
        .lblMetaData_01_Right(0).Caption = sysCaptions_common_metadata(124) ' "Rövid infó"
        .lblMetaData_01_Right(3).Caption = sysCaptions_common_metadata(125) ' "Leírás"
        
        .lblMetaData_02_Left(0).Caption = sysCaptions_common_metadata(170) ' "Közremûködõ"
        .lblMetaData_02_Right(0).Caption = sysCaptions_common_metadata(178) ' "Szereposztás
        .lblMetaData_00_Left(7).Caption = sysCaptions_common_metadata(176) ' "Szerkesztõ"
            
        ' top right
        .lblMetaData_00_Performer1.Caption = sysCaptions_common_metadata(95) ' "Elõadó 1"
        .lblMetaData_00_Performer2.Caption = sysCaptions_common_metadata(96) ' "Elõadó 2"
        .lblMetaData_00_Performer3.Caption = sysCaptions_common_metadata(97) ' "Elõadó 3"
        
        .lblMetaData_00_Role.Caption = sysCaptions_common_metadata(100) ' "Elõadás módja"
        .lblMetaData_00_Language.Caption = sysCaptions_common_metadata(77) ' "Nyelv"
        .lblMetaData_00_Album.Caption = sysCaptions_common_metadata(101) ' "Album"
        .lblMetaData_00_Year.Caption = sysCaptions_common_metadata(89) ' "Év"
        .lblMetaData_00_Publisher.Caption = sysCaptions_common_metadata(103) ' "Kiadó"
        .lblMetaData_00_Author1.Caption = sysCaptions_common_metadata(104) ' "Szerzõ 1"
        .lblMetaData_00_Author2.Caption = sysCaptions_common_metadata(105) ' "Szerzõ 2"
        .lblMetaData_00_Author3.Caption = sysCaptions_common_metadata(106) ' "Szerzõ 3"
        .lblMetaData_07_HighCat.Caption = sysCaptions_common_metadata(126) ' "Kiemelés"
        .lblMetaData_07_Style.Caption = sysCaptions_common_metadata(76) ' "Stílus"
        .lblMetaData_07_Tempo.Caption = sysCaptions_common_metadata(128) ' "Tempó"
        .chkMetaData_07_JingleIsActing.Caption = sysCaptions_common_metadata(146) ' "Automatikus szerkesztésben"
        .chkMetaData_07_SongIsVisible.Caption = sysCaptions_common_metadata(145) ' "Adásban látható"
        .chkMetaData_07_SongIsActing.Caption = sysCaptions_common_metadata(146) ' "Automatikus szerkesztésben"
        
        ' bottom left
        ' felvétel
        .lblMetaData_03_Left(0).Caption = sysCaptions_common_metadata(180) ' "Felvétel"
        .lblMetaData_03_Left(1).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Left(2).Caption = sysCaptions_common_metadata(182) ' "Felvétel helye"
        .lblMetaData_03_Left(3).Caption = sysCaptions_common_metadata(183) ' "Felvétel módja"
        .lblMetaData_03_Left(4).Caption = sysCaptions_common_metadata(184) ' "Digitalizáló"
        
        ' módosítás
        .lblMetaData_03_Left(5).Caption = sysCaptions_common_metadata(185) ' "Módosítás"
        .lblMetaData_03_Left(6).Caption = sysCaptions_common_metadata(186) ' "Módosítva"
        .lblMetaData_03_Left(7).Caption = sysCaptions_common_metadata(187) ' "Mód. helye"
        .lblMetaData_03_Left(8).Caption = sysCaptions_common_metadata(188) ' "Mód. módja"
        .lblMetaData_03_Left(9).Caption = sysCaptions_common_metadata(189) ' "Módosító"
        
        .lblMetaData_03_Left(10).Caption = sysCaptions_common_metadata(190) ' "Forrás"
        .lblMetaData_03_Left(11).Caption = sysCaptions_common_metadata(191) ' "Forráshordozó"
        .lblMetaData_03_Left(12).Caption = sysCaptions_common_metadata(192) ' "Minõség"
        .lblMetaData_03_Left(13).Caption = sysCaptions_common_metadata(193) ' "MFN azonosító"
        .lblMetaData_03_Left(14).Caption = sysCaptions_common_metadata(194) ' "Archív objektum"
        .lblMetaData_03_Left(15).Caption = sysCaptions_common_metadata(195) ' "Archív objektum"
        
        ' bottom right
        ' adatfelvitel
        .lblMetaData_03_Right(0).Caption = sysCaptions_common_metadata(196) ' "Adatfelvitel"
        .lblMetaData_03_Right(1).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Right(2).Caption = sysCaptions_common_metadata(197) ' "Adatf. helye"
        .lblMetaData_03_Right(3).Caption = sysCaptions_common_metadata(198) ' "Adatf. módja"
        .lblMetaData_03_Right(4).Caption = sysCaptions_common_metadata(199) ' "Adatok rögzítõje"
          
        
        ' módosítás
        .lblMetaData_03_Right(5).Caption = Left$(sysCaptions_common_metadata(200), 14) ' = "Adatok módosítása"
        .lblMetaData_03_Right(6).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Right(7).Caption = sysCaptions_common_metadata(187) ' "Mód. helye"
        .lblMetaData_03_Right(8).Caption = sysCaptions_common_metadata(188) ' "Mód. módja"
        .lblMetaData_03_Right(9).Caption = sysCaptions_common_metadata(189) ' "Módosító"
        .lblMetaData_03_Right(10).Caption = sysCaptions_common_metadata(201) ' "Lektoráló"
        .lblMetaData_03_Right(11).Caption = sysCaptions_common_metadata(202) ' "Érvényesség"
        .lblMetaData_03_Right(12).Caption = sysCaptions_common_metadata(203) ' "dátuma"
        
        .lblMetaData_06_Left(0).Caption = sysCaptions_common_metadata(230) ' "Munkaszám"
        .lblMetaData_06_Left(1).Caption = sysCaptions_common_metadata(231) ' "Kiegészítõ"
        .lblMetaData_06_Left(2).Caption = sysCaptions_common_metadata(232) ' "információk"

        
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataSearchComponentsCaption: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub openMainGroups_Search()
On Error GoTo ErrorHandler
    
    Dim selRadioOwner As Long
    
    Dim query As String
    
    selRadioOwner = metaDataRadioOwnerIsMain   ' !!! meg nem fugg a beallitott radiotol
    
    With frm42MetaDataSearchForm
        query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongCategory
        query = query & " WHERE " & defMetaDataForeignKeyTable_ID & " > 0"
        'If selRadioOwner > 0 Then query = query & " WHERE " & defMetaDataForeignKeyTable_RadioID & " = " & selRadioOwner & " OR " & defMetaDataForeignKeyTable_RadioID & " = 0"
        
        query = query & " AND " & defMetaDataForeignKeyTable_Deleted & " = 0"
        If Len(QUERY_songCategory_CAT_VIS) > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_ID & " NOT IN (" & QUERY_songCategory_CAT_VIS & ")"
        query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"
        fillDataCombo_Songs .cboMetaData_07_MainGroup_Song, query, "meta data search: category"
        
         
        query = "SELECT " & defSignalGroupsID & " AS IDF, " & defSignalGroupsTitle & " AS TIF FROM " & defTblSignalGroups
        query = query & " WHERE " & defSignalGroupsID & " > 0"
        query = query & " AND " & defMetaDataForeignKeyTable_Deleted & " = 0"
        'If selRadioOwner > 0 Then query = query & " WHERE " & defSignalGroupsOwnRadio & " = " & selRadioOwner & " OR " & defSignalGroupsOwnRadio & " = 0"
        query = query & " AND " & defMetaDataForeignKeyTable_Deleted & " = 0"
        If Len(QUERY_jingleGroup_CAT_VIS) > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_ID & " NOT IN (" & QUERY_jingleGroup_CAT_VIS & ")"
        query = query & " ORDER BY " & defSignalGroupsTitle & " ASC"
        fillDataCombo_Structure .cboMetaData_07_MainGroup_Jingle, query, "meta data search: jingle group"
    
         
        query = "SELECT " & defCLXGroupsID & " AS IDF, " & defCLXGroupsTitle & " AS TIF FROM " & defTblCLXGroups
        'If selRadioOwner > 0 Then query = query & " WHERE " & defCLXGroupsOwnRadio & " = " & selRadioOwner & " OR " & defCLXGroupsOwnRadio & " = 0"
        query = query & " WHERE " & defCLXGroupsID & " > 0"
        query = query & " AND " & defMetaDataForeignKeyTable_Deleted & " = 0"
        If Len(QUERY_clxGroup_CAT_VIS) > 0 Then query = query & " AND " & defCLXGroupsID & " NOT IN (" & QUERY_clxGroup_CAT_VIS & ")"
        query = query & " ORDER BY " & defCLXGroupsTitle & " ASC"
        fillDataCombo_Structure .cboMetaData_07_MainGroup_CLX, query, "meta data search: clx group"
         
        query = "SELECT " & defVoiceGroupsID & " AS IDF, " & defVoiceGroupsTitle & " AS TIF FROM " & defTblVoiceGroups
        query = query & " WHERE " & defVoiceGroupsID & " > 0"
        query = query & " AND " & defMetaDataForeignKeyTable_Deleted & " = 0"
        'If selRadioOwner > 0 Then query = query & " WHERE " & defVoiceGroupsOwnRadio & " = " & selRadioOwner & " OR " & defVoiceGroupsOwnRadio & " = 0"
        If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"
        query = query & " ORDER BY " & defVoiceGroupsTitle & " ASC"
        fillDataCombo_Structure .cboMetaData_07_MainGroup_Voice, query, "meta data search: voice group"
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openMainGroups_Search: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Public Sub clearSearchComponents()
On Error GoTo ErrorHandler
    
    With frm42MetaDataSearchForm
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(0) left side
        '********************************************************************************************************
        '********************************************************************************************************
        .chkMetaData_07_OwnerRadio.value = 0
        .chkMetaData_07_MainGroup_Song.value = 0
        .chkMetaData_07_MainGroup_Jingle.value = 0
        .chkMetaData_07_MainGroup_CLX.value = 0
        .chkMetaData_07_MainGroup_Voice.value = 0
        .chkMetaData_00_Title.value = 0
        .chkMetaData_00_AlternativeTitle.value = 0
        .chkMetaData_00_Version.value = 0
        .chkMetaData_00_ExtID.value = 0
        .chkMetaData_00_Length.value = 0
        .chkMetaData_01_Text.value = 0
        .chkMetaData_01_Genre.value = 0
        .chkMetaData_01_KeyWords.value = 0
        .chkMetaData_01_ShortInfo.value = 0
        .chkMetaData_01_Description.value = 0
        .chkMetaData_02_Contributor.value = 0
        .chkMetaData_02_Cast.value = 0
        .chkMetaData_00_Editor1.value = 0
        
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(0) right side
        '********************************************************************************************************
        '********************************************************************************************************
        .chkMetaData_00_Performer1.value = 0
        .chkMetaData_00_Performer2.value = 0
        .chkMetaData_00_Performer3.value = 0
        .chkMetaData_00_Role.value = 0
        .chkMetaData_00_Language.value = 0
        .chkMetaData_00_Album.value = 0
        .chkMetaData_00_Year.value = 0
        .chkMetaData_00_Publisher.value = 0
        .chkMetaData_00_Author1.value = 0
        .chkMetaData_00_Author2.value = 0
        .chkMetaData_00_Author1.value = 0
        .chkMetaData_07_HighCat.value = 0
        .chkMetaData_07_Style.value = 0
        .chkMetaData_07_Tempo.value = 0
        .chkMetaData_07_SongIsVisible_CheckBox.value = 0
        .chkMetaData_07_SongIsActing_CheckBox.value = 0
        .chkMetaData_07_JingleIsActing_CheckBox.value = 0
        
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(1) left side
        '********************************************************************************************************
        '********************************************************************************************************
        .chkMetaData_03_RecordDate.value = 0
        .chkMetaData_03_RecordComputer.value = 0
        .chkMetaData_03_RecordMode.value = 0
        .chkMetaData_03_RecorderUser.value = 0
        .chkMetaData_03_RecordModifyDate.value = 0
        .chkMetaData_03_RecordModifyComputer.value = 0
        .chkMetaData_03_RecordModifyMode.value = 0
        .chkMetaData_03_RecordModifyUser.value = 0
        .chkMetaData_03_Source.value = 0
        .chkMetaData_03_SourceHolder.value = 0
        .chkMetaData_03_Quality.value = 0
        .chkMetaData_03_MFNID.value = 0
        .chkMetaData_03_ArchiveRecorder.value = 0
        
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(1) right side
        '********************************************************************************************************
        '********************************************************************************************************
        .chkMetaData_03_DataCreationDate.value = 0
        .chkMetaData_03_DataCreationComputer.value = 0
        .chkMetaData_03_DataCreationMode.value = 0
        .chkMetaData_03_DataCreationUser.value = 0
        .chkMetaData_03_DataModifyDate.value = 0
        .chkMetaData_03_DataModifyComputer.value = 0
        .chkMetaData_03_DataModifyMode.value = 0
        .chkMetaData_03_DataModifyUser.value = 0
        .chkMetaData_03_Reviewer.value = 0
        .chkMetaData_03_ValidityDate.value = 0
        .chkMetaData_03_CopyrightExpirationDate.value = 0
        .chkMetaData_06_JobNumber.value = 0
        .chkMetaData_06_AdditionalInformation.value = 0
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "clearSearchComponents: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Function Query_MetaDataSearch() As String
On Error GoTo ErrorHandler
    
    Dim query As String
    
    
    
    With frm42MetaDataSearchForm
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(0) left side
        '********************************************************************************************************
        '********************************************************************************************************
        If .chkMetaData_07_OwnerRadio.value = 1 Then query = query & " AND " & def_00_RadioID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_OwnerRadio))
        
        If .chkMetaData_07_MainGroup_Song.value = 1 Then query = query & " AND " & def_07_PrimCat & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup_Song))
        If .chkMetaData_07_MainGroup_Jingle.value = 1 Then query = query & " AND " & def_00_JingleGroup & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup_Jingle))
        'If .chkMetaData_07_MainGroup_CLX.value = 1 Then query = query & " AND " & def_07_PrimCat & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup_CLX))
        If .chkMetaData_07_MainGroup_Voice.value = 1 Then query = query & " AND " & def_00_VoiceGroup & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_MainGroup_Voice))
        
        If .chkMetaData_00_Title.value = 1 Then query = query & " AND " & def_00_Title & " LIKE '%" & .txtMetaData_00_Title.text & "%'"
        If .chkMetaData_00_AlternativeTitle.value = 1 Then query = query & " AND " & def_00_TitleAlt & " LIKE '%" & .txtMetaData_00_AlternativeTitle.text & "%'"
        If .chkMetaData_00_Version.value = 1 Then query = query & " AND " & def_00_Version & " LIKE '%" & .txtMetaData_00_Version.text & "%'"
        If .chkMetaData_00_ExtID.value = 1 Then query = query & " AND " & def_00_ExtID & " LIKE '%" & .txtMetaData_00_ExtID.text & "%' OR " & def_00_DataID & " LIKE '" & checkNumeric(Replace(Replace(Replace(.txtMetaData_00_ExtID.text, "D", ""), "S", ""), "V", "")) & "'"
        If .chkMetaData_00_Length.value = 1 Then query = query & " AND " & def_00_MSLength & " >= " & ShortTimeToMS(.mboMetaData_00_LengthFrom.text) & " AND " & def_00_MSLength & " <= " & ShortTimeToMS(.mboMetaData_00_LengthTo.text)
        If .chkMetaData_01_Text.value = 1 Then query = query & " AND " & def_01_Text & " LIKE '%" & .txtMetaData_01_Text.text & "%'"
        If .chkMetaData_01_Genre.value = 1 Then query = query & " AND " & def_01_Genre & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_01_Genre))
        If .chkMetaData_01_KeyWords.value = 1 Then query = query & " AND " & def_01_KeyWords & " LIKE '%" & .txtMetaData_01_KeyWords.text & "%'"
        If .chkMetaData_01_ShortInfo.value = 1 Then query = query & " AND " & def_01_ShortInfo & " LIKE '%" & .txtMetaData_01_ShortInfo.text & "%'"
        If .chkMetaData_01_Description.value = 1 Then query = query & " AND " & def_01_Description & " LIKE '%" & .txtMetaData_01_Description.text & "%'"
        If .chkMetaData_02_Contributor.value = 1 Then query = query & " AND " & def_02_Contributor & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_02_Contributor))
        If .chkMetaData_02_Cast.value = 1 Then query = query & " AND " & def_02_Cast & " LIKE '%" & .txtMetaData_02_Cast.text & "%'"
        If .chkMetaData_00_Editor1.value = 1 Then query = query & " AND (" & def_00_Editor1 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Editor1)) & " OR " & def_00_Editor2 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Editor1)) & ")"
        
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(0) right side
        '********************************************************************************************************
        '********************************************************************************************************
        If .chkMetaData_00_Performer1.value = 1 Then query = query & " AND (" & def_00_Perf1ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(1))) & " OR " & def_00_Perf2ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(1))) & " OR " & def_00_Perf3ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(1))) & ")"
        If .chkMetaData_00_Performer2.value = 1 Then query = query & " AND (" & def_00_Perf1ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(2))) & " OR " & def_00_Perf2ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(2))) & " OR " & def_00_Perf3ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(2))) & ")"
        If .chkMetaData_00_Performer3.value = 1 Then query = query & " AND (" & def_00_Perf1ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(3))) & " OR " & def_00_Perf2ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(3))) & " OR " & def_00_Perf3ID & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Performer(3))) & ")"
        If .chkMetaData_00_Role.value = 1 Then query = query & " AND " & def_00_PerfRole & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Role))
        If .chkMetaData_00_Album.value = 1 Then query = query & " AND " & def_00_Media & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Album))
        If .chkMetaData_00_Year.value = 1 Then query = query & " AND " & def_00_Year & " >= " & .txtMetaData_00_YearFrom.text & " AND " & def_00_Year & " <= " & .txtMetaData_00_YearTo.text
        If .chkMetaData_00_Publisher.value = 1 Then query = query & " AND " & def_00_Publisher & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Publisher))
        If .chkMetaData_00_Author1.value = 1 Then query = query & " AND (" & def_00_Author1 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(1))) & " OR " & def_00_Author2 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(1))) & " OR " & def_00_Author3 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(1))) & ")"
        If .chkMetaData_00_Author2.value = 1 Then query = query & " AND (" & def_00_Author1 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(2))) & " OR " & def_00_Author2 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(2))) & " OR " & def_00_Author3 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(2))) & ")"
        If .chkMetaData_00_Author3.value = 1 Then query = query & " AND (" & def_00_Author1 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(3))) & " OR " & def_00_Author2 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(3))) & " OR " & def_00_Author3 & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Author(3))) & ")"
        If .chkMetaData_07_HighCat.value = 1 Then query = query & " AND " & def_07_HighCat & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_HighCat))
        If .chkMetaData_07_Style.value = 1 Then query = query & " AND " & def_07_Style & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_Style))
        If .chkMetaData_07_Tempo.value = 1 Then query = query & " AND " & def_07_Tempo & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_07_Tempo))
        If .chkMetaData_07_SongIsVisible_CheckBox.value = 1 Then query = query & " AND " & def_07_NotInList & " = " & getCheckBoxValueInverse(.chkMetaData_07_SongIsVisible)
        If .chkMetaData_07_SongIsActing_CheckBox.value = 1 Then query = query & " AND " & def_07_NoPlay & " = " & getCheckBoxValueInverse(.chkMetaData_07_SongIsActing)
        If .chkMetaData_07_JingleIsActing_CheckBox.value = 1 Then query = query & " AND " & def_07_InAutomatic & " = " & getCheckBoxValue(.chkMetaData_07_JingleIsActing)
        
        If .chkMetaData_00_Language.value = 1 Then query = query & " AND " & def_00_Language & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_00_Language))
        
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(1) left side
        '********************************************************************************************************
        '********************************************************************************************************
        If .chkMetaData_03_RecordDate.value = 1 Then query = query & " AND " & def_03_RecordDate & " >= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_RecordDateFrom.value, vbShortDate) & " 00:00:00", "Query_MetaDataSearch") & " AND " & def_03_RecordDate & " <= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_RecordDateTo.value, vbShortDate) & " 23:59:59", "Query_MetaDataSearch")
        If .chkMetaData_03_RecordComputer.value = 1 Then query = query & " AND " & def_03_RecordComputer & " LIKE '%" & .txtMetaData_03_RecordComputer.text & "%'"
        If .chkMetaData_03_RecordMode.value = 1 Then query = query & " AND " & def_03_RecordMode & " LIKE '%" & .txtMetaData_03_RecordMode.text & "%'"
        If .chkMetaData_03_RecorderUser.value = 1 Then query = query & " AND " & def_03_RecordUser & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_RecorderUser))
        
        If .chkMetaData_03_RecordModifyDate.value = 1 Then query = query & " AND " & def_03_RecordModifyDate & " >= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_RecordModifyDateFrom.value, vbShortDate) & " 00:00:00", "Query_MetaDataSearch") & " AND " & def_03_RecordModifyDate & " <= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_RecordModifyDateTo.value, vbShortDate) & " 23:59:59", "Query_MetaDataSearch")
        If .chkMetaData_03_RecordModifyComputer.value = 1 Then query = query & " AND " & def_03_RecordModifyComputer & " LIKE '%" & .txtMetaData_03_RecordModifyComputer.text & "%'"
        If .chkMetaData_03_RecordModifyMode.value = 1 Then query = query & " AND " & def_03_RecordMode & " LIKE '%" & .txtMetaData_03_RecordModifyMode.text & "%'"
        If .chkMetaData_03_RecordModifyUser.value = 1 Then query = query & " AND " & def_03_RecordModifyUser & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_RecordModifyUser))
        If .chkMetaData_03_Source.value = 1 Then query = query & " AND " & def_03_Source & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_Source))
        If .chkMetaData_03_SourceHolder.value = 1 Then query = query & " AND " & def_03_SourceHolder & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_SourceHolder))
        If .chkMetaData_03_Quality.value = 1 Then query = query & " AND " & def_03_Quality & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_Quality))
        If .chkMetaData_03_MFNID.value = 1 Then query = query & " AND " & def_03_MFNID & " LIKE '%" & .txtMetaData_03_MFNID.text & "%'"
        If .chkMetaData_03_ArchiveRecorder.value = 1 Then query = query & " AND " & def_03_ArchiveRecorder & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_ArchiveRecorder))
        
        '********************************************************************************************************
        '********************************************************************************************************
        '*** pctSearchForm(1) right side
        '********************************************************************************************************
        '********************************************************************************************************
        If .chkMetaData_03_DataCreationDate.value = 1 Then query = query & " AND " & def_03_DataCreationDate & " >= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_DataCreationDateFrom.value, vbShortDate) & " 00:00:00", "Query_MetaDataSearch") & " AND " & def_03_DataCreationDate & " <= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_DataCreationDateTo.value, vbShortDate) & " 23:59:59", "Query_MetaDataSearch")
        If .chkMetaData_03_DataCreationComputer.value = 1 Then query = query & " AND " & def_03_DataCreationComputer & " LIKE '%" & .txtMetaData_03_DataCreationComputer.text & "%'"
        If .chkMetaData_03_DataCreationMode.value = 1 Then query = query & " AND " & def_03_DataCreationMode & " LIKE '%" & .txtMetaData_03_DataCreationMode.text & "%'"
        If .chkMetaData_03_DataCreationUser.value = 1 Then query = query & " AND " & def_03_DataCreationUser & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_DataCreationUser))
        
        If .chkMetaData_03_DataModifyDate.value = 1 Then query = query & " AND " & def_03_DataModifyDate & " >= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_DataModifyDateFrom.value, vbShortDate) & " 00:00:00", "Query_MetaDataSearch") & " AND " & def_03_DataModifyDate & " <= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_DataModifyDateTo.value, vbShortDate) & " 23:59:59", "Query_MetaDataSearch")
        If .chkMetaData_03_DataModifyComputer.value = 1 Then query = query & " AND " & def_03_DataModifyComputer & " LIKE '%" & .txtMetaData_03_DataModifyComputer.text & "%'"
        If .chkMetaData_03_DataModifyMode.value = 1 Then query = query & " AND " & def_03_DataModifyMode & " LIKE '%" & .txtMetaData_03_DataModifyMode.text & "%'"
        If .chkMetaData_03_DataModifyUser.value = 1 Then query = query & " AND " & def_03_DataModifyUser & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_DataModifyUser))
        If .chkMetaData_03_Reviewer.value = 1 Then query = query & " AND " & def_03_Reviewer & " = " & checkLongNumeric(getDataCBO_ID(.cboMetaData_03_Reviewer))
        If .chkMetaData_03_ValidityDate.value = 1 Then query = query & " AND " & def_03_ValidityDate & " >= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_ValidityDateFrom.value, vbShortDate) & " 00:00:00", "Query_MetaDataSearch") & " AND " & def_03_ValidityDate & " <= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_ValidityDateTo.value, vbShortDate) & " 23:59:59", "Query_MetaDataSearch")
        If .chkMetaData_03_CopyrightExpirationDate.value = 1 Then query = query & " AND " & def_03_CopyrightExpirationDate & " >= " & NormalToUnix(FormatDateTime(.dtpMetaData_03_CopyrightExpirationDateFrom.value, vbShortDate) & " 00:00:00", "Query_MetaDataSearch") & " AND " & def_03_CopyrightExpirationDate & " <= " & NormalToUnix(Format(.dtpMetaData_03_CopyrightExpirationDateTo.value, vbShortDate) & " 23:59:59", "Query_MetaDataSearch")
        If .chkMetaData_06_JobNumber.value = 1 Then query = query & " AND " & def_06_JobNumber & " LIKE '%" & .txtMetaData_06_JobNumber.text & "%'"
        If .chkMetaData_06_AdditionalInformation.value = 1 Then query = query & " AND " & def_06_AdditionalInformation & " LIKE '%" & .txtMetaData_06_AdditionalInformation.text & "%'"
    End With
    
    
    Query_MetaDataSearch = query
    
ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "clearSearchComponents: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromFunction
End Function

Public Sub setSearchComponentColor(selComponent As String, selValue As Integer)
On Error GoTo ErrorHandler

    
    With frm42MetaDataSearchForm
        Select Case selComponent
            '*** pctSearchForm(0) left side
            Case "07_OwnerRadio"
                If selValue = 0 Then
                    .cboMetaData_07_OwnerRadio.backColor = &HFFFFFF
                    '.cboMetaData_07_OwnerRadio.Locked = True
                Else
                    .cboMetaData_07_OwnerRadio.backColor = &HFFFF00
                    '.cboMetaData_07_OwnerRadio.Locked = False
                End If
                
            Case "07_MainGroup_Song"
                If selValue = 0 Then
                    .cboMetaData_07_MainGroup_Song.backColor = &HFFFFFF
                    '.cboMetaData_07_MainGroup_Song.Locked = True
                Else
                    .cboMetaData_07_MainGroup_Song.backColor = &HFFFF00
                    '.cboMetaData_07_MainGroup_Song.Locked = False
                End If
            
            Case "07_MainGroup_Jingle"
                If selValue = 0 Then
                    .cboMetaData_07_MainGroup_Jingle.backColor = &HFFFFFF
                    '.cboMetaData_07_MainGroup_Jingle.Locked = True
                Else
                    .cboMetaData_07_MainGroup_Jingle.backColor = &HFFFF00
                    '.cboMetaData_07_MainGroup_Jingle.Locked = False
                End If
            
            Case "07_MainGroup_CLX"
                If selValue = 0 Then
                    .cboMetaData_07_MainGroup_CLX.backColor = &HFFFFFF
                    '.cboMetaData_07_MainGroup_CLX.Locked = True
                Else
                    .cboMetaData_07_MainGroup_CLX.backColor = &HFFFF00
                    '.cboMetaData_07_MainGroup_CLX.Locked = False
                End If
            
            Case "07_MainGroup_Voice"
                If selValue = 0 Then
                    .cboMetaData_07_MainGroup_Voice.backColor = &HFFFFFF
                    '.cboMetaData_07_MainGroup_Voice.Locked = True
                Else
                    .cboMetaData_07_MainGroup_Voice.backColor = &HFFFF00
                    '.cboMetaData_07_MainGroup_Voice.Locked = False
                End If
                
            Case "00_Title"
                If selValue = 0 Then
                    .txtMetaData_00_Title.backColor = &HFFFFFF
                    '.txtMetaData_00_Title.Locked = True
                Else
                    .txtMetaData_00_Title.backColor = &HFFFF00
                    '.txtMetaData_00_Title.Locked = False
                End If
                
            Case "00_AlternativeTitle"
                If selValue = 0 Then
                    .txtMetaData_00_AlternativeTitle.backColor = &HFFFFFF
                    '.txtMetaData_00_AlternativeTitle.Locked = True
                Else
                    .txtMetaData_00_AlternativeTitle.backColor = &HFFFF00
                    '.txtMetaData_00_AlternativeTitle.Locked = False
                End If
                
            Case "00_Version"
                If selValue = 0 Then
                    .txtMetaData_00_Version.backColor = &HFFFFFF
                    '.txtMetaData_00_Version.Locked = True
                Else
                    .txtMetaData_00_Version.backColor = &HFFFF00
                    '.txtMetaData_00_Version.Locked = False
                End If
            
            Case "00_ExtID"
                If selValue = 0 Then
                    .txtMetaData_00_ExtID.backColor = &HFFFFFF
                    '.txtMetaData_00_ExtID.Locked = True
                Else
                    .txtMetaData_00_ExtID.backColor = &HFFFF00
                    '.txtMetaData_00_ExtID.Locked = False
                End If
            
            Case "00_Length"
                If selValue = 0 Then
                    .mboMetaData_00_LengthFrom.backColor = &HFFFFFF
                    .mboMetaData_00_LengthTo.backColor = &HFFFFFF
                    
                    '.mboMetaData_00_LengthFrom.Enabled = False
                    '.mboMetaData_00_LengthTo.Enabled = False
                Else
                    .mboMetaData_00_LengthFrom.backColor = &HFFFF00
                    .mboMetaData_00_LengthTo.backColor = &HFFFF00
                    
                    '.mboMetaData_00_LengthFrom.Enabled = True
                    '.mboMetaData_00_LengthTo.Enabled = True
                End If
            
            Case "01_Text"
                If selValue = 0 Then
                    .txtMetaData_01_Text.backColor = &HFFFFFF
                    '.txtMetaData_01_Text.Locked = True
                Else
                    .txtMetaData_01_Text.backColor = &HFFFF00
                    '.txtMetaData_01_Text.Locked = False
                End If
                
            Case "01_Genre"
                If selValue = 0 Then
                    .cboMetaData_01_Genre.backColor = &HFFFFFF
                    '.cboMetaData_01_Genre.Locked = True
                Else
                    .cboMetaData_01_Genre.backColor = &HFFFF00
                    '.cboMetaData_01_Genre.Locked = False
                End If
                
            Case "01_KeyWords"
                If selValue = 0 Then
                    .txtMetaData_01_KeyWords.backColor = &HFFFFFF
                    '.txtMetaData_01_KeyWords.Locked = True
                Else
                    .txtMetaData_01_KeyWords.backColor = &HFFFF00
                    '.txtMetaData_01_KeyWords.Locked = False
                End If
                
            Case "01_ShortInfo"
                If selValue = 0 Then
                    .txtMetaData_01_ShortInfo.backColor = &HFFFFFF
                    '.txtMetaData_01_ShortInfo.Locked = True
                Else
                    .txtMetaData_01_ShortInfo.backColor = &HFFFF00
                    '.txtMetaData_01_ShortInfo.Locked = False
                End If
                
            Case "01_Description"
                If selValue = 0 Then
                    .txtMetaData_01_Description.backColor = &HFFFFFF
                    '.txtMetaData_01_Description.Locked = True
                Else
                    .txtMetaData_01_Description.backColor = &HFFFF00
                    '.txtMetaData_01_Description.Locked = False
                End If
            
            Case "02_Contributor"
                If selValue = 0 Then
                    .cboMetaData_02_Contributor.backColor = &HFFFFFF
                    '.cboMetaData_02_Contributor.Locked = True
                Else
                    .cboMetaData_02_Contributor.backColor = &HFFFF00
                    '.cboMetaData_02_Contributor.Locked = False
                End If
                
            Case "02_Cast"
                If selValue = 0 Then
                    .txtMetaData_02_Cast.backColor = &HFFFFFF
                    '.txtMetaData_02_Cast.Locked = True
                Else
                    .txtMetaData_02_Cast.backColor = &HFFFF00
                    '.txtMetaData_02_Cast.Locked = False
                End If
                
            Case "00_Editor1"
                If selValue = 0 Then
                    .cboMetaData_00_Editor1.backColor = &HFFFFFF
                    '.cboMetaData_00_Editor1.Locked = True
                Else
                    .cboMetaData_00_Editor1.backColor = &HFFFF00
                    '.cboMetaData_00_Editor1.Locked = False
                End If
            
            '*** pctSearchForm(0) right side
            Case "00_Performer1"
                If selValue = 0 Then
                    .cboMetaData_00_Performer(1).backColor = &HFFFFFF
                    '.cboMetaData_00_Performer(1).Locked = True
                Else
                    .cboMetaData_00_Performer(1).backColor = &HFFFF00
                    '.cboMetaData_00_Performer(1).Locked = False
                End If
            
            Case "00_Performer2"
                If selValue = 0 Then
                    .cboMetaData_00_Performer(2).backColor = &HFFFFFF
                    '.cboMetaData_00_Performer(2).Locked = True
                Else
                    .cboMetaData_00_Performer(2).backColor = &HFFFF00
                    '.cboMetaData_00_Performer(2).Locked = False
                End If
                
            Case "00_Performer3"
                If selValue = 0 Then
                    .cboMetaData_00_Performer(3).backColor = &HFFFFFF
                    '.cboMetaData_00_Performer(3).Locked = True
                Else
                    .cboMetaData_00_Performer(3).backColor = &HFFFF00
                    '.cboMetaData_00_Performer(3).Locked = False
                End If
                
            Case "00_Role"
                If selValue = 0 Then
                    .cboMetaData_00_Role.backColor = &HFFFFFF
                    '.cboMetaData_00_Role.Locked = True
                Else
                    .cboMetaData_00_Role.backColor = &HFFFF00
                    '.cboMetaData_00_Role.Locked = False
                End If
            
            Case "00_Language"
                If selValue = 0 Then
                    .cboMetaData_00_Language.backColor = &HFFFFFF
                    '.cboMetaData_00_Language.Locked = True
                Else
                    .cboMetaData_00_Language.backColor = &HFFFF00
                    '.cboMetaData_00_Language.Locked = False
                End If
                
            Case "00_Album"
                If selValue = 0 Then
                    .cboMetaData_00_Album.backColor = &HFFFFFF
                    '.cboMetaData_00_Album.Locked = True
                Else
                    .cboMetaData_00_Album.backColor = &HFFFF00
                    '.cboMetaData_00_Album.Locked = False
                End If
                
            Case "00_Year"
                If selValue = 0 Then
                    .txtMetaData_00_YearFrom.backColor = &HFFFFFF
                    .txtMetaData_00_YearTo.backColor = &HFFFFFF
                    
                    '.txtMetaData_00_YearFrom.Locked = True
                    '.txtMetaData_00_YearTo.Locked = True
                Else
                    .txtMetaData_00_YearFrom.backColor = &HFFFF00
                    .txtMetaData_00_YearTo.backColor = &HFFFF00
                    
                    '.txtMetaData_00_YearFrom.Locked = False
                    '.txtMetaData_00_YearTo.Locked = False
                End If
            
            Case "00_Publisher"
                If selValue = 0 Then
                    .cboMetaData_00_Publisher.backColor = &HFFFFFF
                    '.cboMetaData_00_Publisher.Locked = True
                Else
                    .cboMetaData_00_Publisher.backColor = &HFFFF00
                    '.cboMetaData_00_Publisher.Locked = False
                End If
                
            Case "00_Author1"
                If selValue = 0 Then
                    .cboMetaData_00_Author(1).backColor = &HFFFFFF
                    '.cboMetaData_00_Author(1).Locked = True
                Else
                    .cboMetaData_00_Author(1).backColor = &HFFFF00
                    '.cboMetaData_00_Author(1).Locked = False
                End If
                
            Case "00_Author2"
                If selValue = 0 Then
                    .cboMetaData_00_Author(2).backColor = &HFFFFFF
                    '.cboMetaData_00_Author(2).Locked = True
                Else
                    .cboMetaData_00_Author(2).backColor = &HFFFF00
                    '.cboMetaData_00_Author(2).Locked = False
                End If
                
            Case "00_Author3"
                If selValue = 0 Then
                    .cboMetaData_00_Author(3).backColor = &HFFFFFF
                    '.cboMetaData_00_Author(3).Locked = True
                Else
                    .cboMetaData_00_Author(3).backColor = &HFFFF00
                    '.cboMetaData_00_Author(3).Locked = False
                End If
                
            Case "07_HighCat"
                If selValue = 0 Then
                    .cboMetaData_07_HighCat.backColor = &HFFFFFF
                    '.cboMetaData_07_HighCat.Locked = True
                Else
                    .cboMetaData_07_HighCat.backColor = &HFFFF00
                    '.cboMetaData_07_HighCat.Locked = False
                End If
                
            Case "07_Style"
                If selValue = 0 Then
                    .cboMetaData_07_Style.backColor = &HFFFFFF
                    '.cboMetaData_07_Style.Locked = True
                Else
                    .cboMetaData_07_Style.backColor = &HFFFF00
                    '.cboMetaData_07_Style.Locked = False
                End If
                
            Case "07_Tempo"
                If selValue = 0 Then
                    .cboMetaData_07_Tempo.backColor = &HFFFFFF
                    '.cboMetaData_07_Tempo.Locked = True
                Else
                    .cboMetaData_07_Tempo.backColor = &HFFFF00
                    '.cboMetaData_07_Tempo.Locked = False
                End If
                
            Case "07_SongIsVisible"
                If selValue = 0 Then
                    .chkMetaData_07_SongIsVisible.Enabled = False
                Else
                    .chkMetaData_07_SongIsVisible.Enabled = True
                End If
                
            Case "07_SongIsActing"
                If selValue = 0 Then
                    .chkMetaData_07_SongIsActing.Enabled = False
                Else
                    .chkMetaData_07_SongIsActing.Enabled = True
                End If
                
            Case "07_JingleIsActing"
                If selValue = 0 Then
                    .chkMetaData_07_JingleIsActing.Enabled = False
                Else
                    .chkMetaData_07_JingleIsActing.Enabled = True
                End If
                
            '*** pctSearchForm(1) left side
            Case "03_RecordDate"
                If selValue = 0 Then
                    .asxMetaData_03_RecordDateFrom.backColor = &HFFFFFF
                    .asxMetaData_03_RecordDateTo.backColor = &HFFFFFF
                    
                    '.dtpMetaData_03_RecordDateFrom.Enabled = False
                    '.dtpMetaData_03_RecordDateTo.Enabled = False
                Else
                    .asxMetaData_03_RecordDateFrom.backColor = &HFFFF00
                    .asxMetaData_03_RecordDateTo.backColor = &HFFFF00
                    
                    '.dtpMetaData_03_RecordDateFrom.Enabled = True
                    '.dtpMetaData_03_RecordDateTo.Enabled = True
                End If
                
            Case "03_RecordComputer"
                If selValue = 0 Then
                    .txtMetaData_03_RecordComputer.backColor = &HFFFFFF
                    '.txtMetaData_03_RecordComputer.Locked = True
                Else
                    .txtMetaData_03_RecordComputer.backColor = &HFFFF00
                    '.txtMetaData_03_RecordComputer.Locked = False
                End If
                
            Case "03_RecordMode"
                If selValue = 0 Then
                    .txtMetaData_03_RecordMode.backColor = &HFFFFFF
                    '.txtMetaData_03_RecordMode.Locked = True
                Else
                    .txtMetaData_03_RecordMode.backColor = &HFFFF00
                    '.txtMetaData_03_RecordMode.Locked = False
                End If
                
            Case "03_RecorderUser"
                If selValue = 0 Then
                    .cboMetaData_03_RecorderUser.backColor = &HFFFFFF
                    '.cboMetaData_03_RecorderUser.Locked = True
                Else
                    .cboMetaData_03_RecorderUser.backColor = &HFFFF00
                    '.cboMetaData_03_RecorderUser.Locked = False
                End If
                
            Case "03_RecordModifyDate"
                If selValue = 0 Then
                    .asxMetaData_03_RecordModifyDateFrom.backColor = &HFFFFFF
                    .asxMetaData_03_RecordModifyDateTo.backColor = &HFFFFFF
                    
                    '.dtpMetaData_03_RecordModifyDateFrom.Enabled = False
                    '.dtpMetaData_03_RecordModifyDateTo.Enabled = False
                Else
                    .asxMetaData_03_RecordModifyDateFrom.backColor = &HFFFF00
                    .asxMetaData_03_RecordModifyDateTo.backColor = &HFFFF00
                    
                    '.dtpMetaData_03_RecordModifyDateFrom.Enabled = True
                    '.dtpMetaData_03_RecordModifyDateTo.Enabled = True
                End If
            
            Case "03_RecordModifyComputer"
                If selValue = 0 Then
                    .txtMetaData_03_RecordModifyComputer.backColor = &HFFFFFF
                    '.txtMetaData_03_RecordModifyComputer.Locked = True
                Else
                    .txtMetaData_03_RecordModifyComputer.backColor = &HFFFF00
                    '.txtMetaData_03_RecordModifyComputer.Locked = False
                End If
            
            Case "03_RecordModifyMode"
                If selValue = 0 Then
                    .txtMetaData_03_RecordModifyMode.backColor = &HFFFFFF
                    '.txtMetaData_03_RecordModifyMode.Locked = True
                Else
                    .txtMetaData_03_RecordModifyMode.backColor = &HFFFF00
                    '.txtMetaData_03_RecordModifyMode.Locked = False
                End If
                
            Case "03_RecordModifyUser"
                If selValue = 0 Then
                    .cboMetaData_03_RecordModifyUser.backColor = &HFFFFFF
                    '.cboMetaData_03_RecordModifyUser.Locked = True
                Else
                    .cboMetaData_03_RecordModifyUser.backColor = &HFFFF00
                    '.cboMetaData_03_RecordModifyUser.Locked = False
                End If
                
            Case "03_Source"
                If selValue = 0 Then
                    .cboMetaData_03_Source.backColor = &HFFFFFF
                    '.cboMetaData_03_Source.Locked = True
                Else
                    .cboMetaData_03_Source.backColor = &HFFFF00
                    '.cboMetaData_03_Source.Locked = False
                End If
            
            Case "03_SourceHolder"
                If selValue = 0 Then
                    .cboMetaData_03_SourceHolder.backColor = &HFFFFFF
                    '.cboMetaData_03_SourceHolder.Locked = True
                Else
                    .cboMetaData_03_SourceHolder.backColor = &HFFFF00
                    '.cboMetaData_03_SourceHolder.Locked = False
                End If
            
            Case "03_Quality"
                If selValue = 0 Then
                    .cboMetaData_03_Quality.backColor = &HFFFFFF
                    '.cboMetaData_03_Quality.Locked = True
                Else
                    .cboMetaData_03_Quality.backColor = &HFFFF00
                    '.cboMetaData_03_Quality.Locked = False
                End If
            
            Case "03_MFNID"
                If selValue = 0 Then
                    .txtMetaData_03_MFNID.backColor = &HFFFFFF
                    '.txtMetaData_03_MFNID.Locked = True
                Else
                    .txtMetaData_03_MFNID.backColor = &HFFFF00
                    '.txtMetaData_03_MFNID.Locked = False
                End If
            
            Case "03_ArchiveRecorder"
                If selValue = 0 Then
                    .cboMetaData_03_ArchiveRecorder.backColor = &HFFFFFF
                    '.cboMetaData_03_ArchiveRecorder.Locked = True
                Else
                    .cboMetaData_03_ArchiveRecorder.backColor = &HFFFF00
                    '.cboMetaData_03_ArchiveRecorder.Locked = False
                End If
                
            
            '*** pctSearchForm(1) right side
            Case "03_DataCreationDate"
                If selValue = 0 Then
                    .asxMetaData_03_DataCreationDateFrom.backColor = &HFFFFFF
                    .asxMetaData_03_DataCreationDateTo.backColor = &HFFFFFF
                    
                    '.dtpMetaData_03_DataCreationDateFrom.Enabled = False
                    '.dtpMetaData_03_DataCreationDateTo.Enabled = False
                Else
                    .asxMetaData_03_DataCreationDateFrom.backColor = &HFFFF00
                    .asxMetaData_03_DataCreationDateTo.backColor = &HFFFF00
                    
                    '.dtpMetaData_03_DataCreationDateFrom.Enabled = True
                    '.dtpMetaData_03_DataCreationDateTo.Enabled = True
                End If
                
            Case "03_DataCreationComputer"
                If selValue = 0 Then
                    .txtMetaData_03_DataCreationComputer.backColor = &HFFFFFF
                    '.txtMetaData_03_DataCreationComputer.Locked = True
                Else
                    .txtMetaData_03_DataCreationComputer.backColor = &HFFFF00
                    '.txtMetaData_03_DataCreationComputer.Locked = False
                End If
            
            Case "03_DataCreationMode"
                If selValue = 0 Then
                    .txtMetaData_03_DataCreationMode.backColor = &HFFFFFF
                    '.txtMetaData_03_DataCreationMode.Locked = True
                Else
                    .txtMetaData_03_DataCreationMode.backColor = &HFFFF00
                    '.txtMetaData_03_DataCreationMode.Locked = False
                End If
            
            Case "03_DataCreationUser"
                If selValue = 0 Then
                    .cboMetaData_03_DataCreationUser.backColor = &HFFFFFF
                    '.cboMetaData_03_DataCreationUser.Locked = True
                Else
                    .cboMetaData_03_DataCreationUser.backColor = &HFFFF00
                    '.cboMetaData_03_DataCreationUser.Locked = False
                End If
            
            Case "03_DataModifyDate"
                If selValue = 0 Then
                    .asxMetaData_03_DataModifyDateFrom.backColor = &HFFFFFF
                    .asxMetaData_03_DataModifyDateTo.backColor = &HFFFFFF
                    
                    '.dtpMetaData_03_DataModifyDateFrom.Enabled = False
                    '.dtpMetaData_03_DataModifyDateTo.Enabled = False
                Else
                    .asxMetaData_03_DataModifyDateFrom.backColor = &HFFFF00
                    .asxMetaData_03_DataModifyDateTo.backColor = &HFFFF00
                    
                    '.dtpMetaData_03_DataModifyDateFrom.Enabled = True
                    '.dtpMetaData_03_DataModifyDateTo.Enabled = True
                End If
            
            Case "03_DataModifyComputer"
                If selValue = 0 Then
                    .txtMetaData_03_DataModifyComputer.backColor = &HFFFFFF
                    '.txtMetaData_03_DataModifyComputer.Locked = True
                Else
                    .txtMetaData_03_DataModifyComputer.backColor = &HFFFF00
                    '.txtMetaData_03_DataModifyComputer.Locked = False
                End If
            
            Case "03_DataModifyMode"
                If selValue = 0 Then
                    .txtMetaData_03_DataModifyMode.backColor = &HFFFFFF
                    '.txtMetaData_03_DataModifyMode.Locked = True
                Else
                    .txtMetaData_03_DataModifyMode.backColor = &HFFFF00
                    '.txtMetaData_03_DataModifyMode.Locked = False
                End If
            
            Case "03_DataModifyUser"
                If selValue = 0 Then
                    .cboMetaData_03_DataModifyUser.backColor = &HFFFFFF
                    '.cboMetaData_03_DataModifyUser.Locked = True
                Else
                    .cboMetaData_03_DataModifyUser.backColor = &HFFFF00
                    '.cboMetaData_03_DataModifyUser.Locked = False
                End If
            
            Case "03_Reviewer"
                If selValue = 0 Then
                    .cboMetaData_03_Reviewer.backColor = &HFFFFFF
                    '.cboMetaData_03_Reviewer.Locked = True
                Else
                    .cboMetaData_03_Reviewer.backColor = &HFFFF00
                    '.cboMetaData_03_Reviewer.Locked = False
                End If
                
            Case "03_ValidityDate"
                If selValue = 0 Then
                    .asxMetaData_03_ValidityDateFrom.backColor = &HFFFFFF
                    .asxMetaData_03_ValidityDateTo.backColor = &HFFFFFF
                    
                    '.dtpMetaData_03_ValidityDateFrom.Enabled = False
                    '.dtpMetaData_03_ValidityDateTo.Enabled = False
                Else
                    .asxMetaData_03_ValidityDateFrom.backColor = &HFFFF00
                    .asxMetaData_03_ValidityDateTo.backColor = &HFFFF00
                    
                    '.dtpMetaData_03_ValidityDateFrom.Enabled = True
                    '.dtpMetaData_03_ValidityDateTo.Enabled = True
                End If
            
            Case "03_CopyrightExpirationDate"
                If selValue = 0 Then
                    .asxMetaData_03_CopyrightExpirationDateFrom.backColor = &HFFFFFF
                    .asxMetaData_03_CopyrightExpirationDateTo.backColor = &HFFFFFF
                    
                    '.dtpMetaData_03_CopyrightExpirationDateFrom.Enabled = False
                    '.dtpMetaData_03_CopyrightExpirationDateTo.Enabled = False
                Else
                    .asxMetaData_03_CopyrightExpirationDateFrom.backColor = &HFFFF00
                    .asxMetaData_03_CopyrightExpirationDateTo.backColor = &HFFFF00
                    
                    '.dtpMetaData_03_CopyrightExpirationDateFrom.Enabled = True
                    '.dtpMetaData_03_CopyrightExpirationDateTo.Enabled = True
                End If
                
            Case "06_JobNumber"
                If selValue = 0 Then
                    .txtMetaData_06_JobNumber.backColor = &HFFFFFF
                    '.txtMetaData_06_JobNumber.Locked = True
                Else
                    .txtMetaData_06_JobNumber.backColor = &HFFFF00
                    '.txtMetaData_06_JobNumber.Locked = False
                End If
            
            Case "06_AdditionalInformation"
                If selValue = 0 Then
                    .txtMetaData_06_AdditionalInformation.backColor = &HFFFFFF
                    '.txtMetaData_06_AdditionalInformation.Locked = True
                Else
                    .txtMetaData_06_AdditionalInformation.backColor = &HFFFF00
                    '.txtMetaData_06_AdditionalInformation.Locked = False
                End If
                
        End Select
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSearchComponentColor: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
