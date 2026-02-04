Attribute VB_Name = "modComDB_MetaData_Database_Functions"
Option Explicit

'******************************************************************************************************
'******************************************************************************************************
'*** common
'******************************************************************************************************
'******************************************************************************************************

Public radioArray() As String  ' short name
Public clxTimeArray() As Long

' main
Public userArray() As String
Public userShortNameArray() As String
Public userEmailArray() As String

Public radioTitleArray() As String

Public radioHostArray() As String
Public radioPortArray() As String

Public nrOfRadiosPublic As Integer


'******************************************************************************************************
'******************************************************************************************************
'*** songs
'******************************************************************************************************
'******************************************************************************************************

Public catShortTitleArray() As String
Public catColorArray() As Long
Public catColorArrayString() As String
Public highCatArray() As String

Public performersArray() As String
Public styleArray() As String
Public songCategoryArray() As String
Public songCategoryRadioIDArray() As Long
Public songCategoryDeletedArray() As Long   ' added 20110416 preserve deleted groups

Public performerGroupsIDArray() As String   'added 20110128      ' ID is performerID, content is groupID
Public performerMembersInGroupsArray() As String ' added 20110129, ID is performerID, content is other performers in groups, that contains performer


Public langArray() As String
Public tempoArray() As String
Public publArray() As String
Public authorArray() As String
Public yearArray() As Integer
Public bpmArray() As String

Public extIDArray_Songs() As String
Public extIDArray_Jingles() As String


'******************************************************************************************************
'******************************************************************************************************
'*** news
'******************************************************************************************************
'******************************************************************************************************
Public jingleGroupArray() As String
Public jingleGroupRadioIDArray() As Long
Public jingleGroupDeletedArray() As Long   ' added 20110416 preserve deleted groups


Public clxGroupArray() As String
Public clxGroupRadioIDArray() As Long
Public clxGroupDeletedArray() As Long   ' added 20110416 preserve deleted groups


Public voiceGroupArray() As String
Public voiceGroupRadioIDArray() As Long
Public voiceGroupDeletedArray() As Long   ' added 20110416 preserve deleted groups

Public voiceGroupMainGroupArray() ' news, news-interview, other


Public newsGroupArray() As String


' related to radio
Public newsGroupRadioIDArray() As Long

Public newsGroupPrefixArray() As String

' related to voiceGroup (news and interviews)
Public newsGroupVoiceGroupArray() As Long
Public newsGroupVoiceGroupInterviewArray() As Long

Public newsJobArray() As Long

'new fields:
'news groups(Options): RadioID
'sub cats:  mainCatID

Public newsCatArray() As String      ' contains all categories
Public newsCatColorArray() As Long ' contains colors of all categories
Public newsCatColorIDArray() As Long ' contains color ID-s of all categories (for use in imagelist)
Public newsCatGroupIDArray() As Long     ' every category has is a child of a group, this array cantains ID-s of groups

Public newsSubCatArray() As String
Public newsSubCatMainCatIDArray() As Long



Public voiceGroupMinQuotaArray() As Long
Public voiceGroupMaxQuotaArray() As Long
Public voiceGroupNotifyIsOnArray() As Long
Public voiceGroupNotifyUserIDArray() As Long




'******************************************************************************************************
'******************************************************************************************************
'*** arrays SET
'******************************************************************************************************
'******************************************************************************************************

Public Sub setUserArray()
On Error GoTo ErrorHandler
    
    Erase userArray
    Erase userShortNameArray
    Erase userEmailArray
    
    userArray = getAngleArray_Structures("userArray", defUserTable, defUserTableID, defUserName)
    userShortNameArray = getAngleArray_Structures("usershortname", defUserTable, defUserTableID, defUserLogin)
    userEmailArray = getAngleArray_Structures("useremail", defUserTable, defUserTableID, defUserEmail)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setUserArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setRadioArray()
On Error GoTo ErrorHandler
    
    Erase radioArray
    radioArray = getAngleArray_Structures("radioarray", defTblRadios, defRadioID, defRadioShTitle)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setRadioArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setRadioTitleArray()
On Error GoTo ErrorHandler
    
    Erase radioTitleArray
    radioTitleArray = getAngleArray_Structures("radiotitle", defTblRadios, defRadioID, defRadioTitle)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setRadioTitleArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setRadioHostArray()
On Error GoTo ErrorHandler
    
    radioHostArray = getAngleArray_Structures("radioArray", defTblRadios, defRadioID, defRadioPlayerHost)
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector setRadioHostArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setRadioPortArray()
On Error GoTo ErrorHandler
    
    radioPortArray = getAngleArray_Structures("radioArray", defTblRadios, defRadioID, defRadioPlayerPort)
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector setRadioPortArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Function getNrOfRadios() As Integer
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim nrOfRadios As Integer
    
    If (Not radioArray) = True Then
        
    Else
        For i = 0 To UBound(radioArray())
            If Len(getAvailableElementString(radioArray, i)) > 0 Then
                nrOfRadios = nrOfRadios + 1
            End If
        Next i
    End If
    
    getNrOfRadios = nrOfRadios
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getNrOfRadios: " & Err.Number & "  " & Err.Description)
End Function

Public Sub setSongCategoryArray()
On Error GoTo ErrorHandler
    
    Erase songCategoryArray
    songCategoryArray = getAngleArray_Main("setSongCategoryArray", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSongCategoryArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setSongCategoryRadioIDArray()
On Error GoTo ErrorHandler
    
    Erase songCategoryRadioIDArray
    songCategoryRadioIDArray = getAngleArray_Main_Long("setSongCategoryRadioIDArray", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_RadioID)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSongCategoryRadioIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setSongCategoryDeletedArray()
On Error GoTo ErrorHandler
    
    Erase songCategoryDeletedArray
    songCategoryDeletedArray = getAngleArray_Main_Long("setSongCategoryDeletedArray", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Deleted)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSongCategoryDeletedArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setCatShortTitleArray()
    Erase catShortTitleArray
    catShortTitleArray() = getAngleArray_Main("setCatShortTitleArray", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defSongCategoryShortTitle)
End Sub

Public Sub setHighCatArray()
    Erase highCatArray
    highCatArray() = getAngleArray_WithQuery_Main("setHighCatArray", def_00_DataID, def_07_HighCat, "SELECT " & def_00_DataID & ", " & def_07_HighCat & " FROM " & defTblSong & " WHERE " & def_07_HighCat & " > 0 ORDER BY " & def_00_DataID & " ASC")
End Sub

Public Sub setPerformer_GroupsID_Array()
On Error GoTo ErrorHandler
    
    Erase performerGroupsIDArray
    
    Dim rs As ADODB.Recordset
    
    Dim selCommand As String
    Dim commandArray() As String
    Dim i As Integer ' index of commandArray
    Dim selPerfID As Long   ' ID of performer in array
    Dim selGroupID As Long
    
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & defTblMetaDataPerformerGroup & " ORDER BY " & defMetaDataForeignKeyTable_ID & " ASC", frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        selGroupID = rs(defMetaDataForeignKeyTable_ID)
        selCommand = Trim(Format(rs(defSongPerfGroupCommand)))
        
        If Len(selCommand) > 0 Then
            commandArray = Split(selCommand, "|")
            If (Not commandArray) = True Then
        
            Else
                For i = 0 To UBound(commandArray)
                    selPerfID = checkLongNumeric(commandArray(i))
                    If selPerfID > 0 Then
                        Call insertPerformerGroupsIDToArray(selPerfID, selGroupID)              ' performerID with groupID's
                        Call insertPerformerGroupMembersCommandToArray(selPerfID, selCommand)   ' performerID with other members in groups
                    End If
                Next i
            End If
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPerformer_GroupsID_Array: " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
End Sub

Private Sub insertPerformerGroupsIDToArray(performerID As Long, groupID As Long)
On Error GoTo ErrorHandler
    
    Dim lastIndex As Long
    
    If (Not performerGroupsIDArray) = True Then
        lastIndex = 0
    Else
        lastIndex = UBound(performerGroupsIDArray)
    End If
    
    If performerID > lastIndex Then ReDim Preserve performerGroupsIDArray(performerID)
    performerGroupsIDArray(performerID) = performerGroupsIDArray(performerID) & groupID & "|"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "insertPerformerGroupsIDToArray: " & Err.Description & " " & Erl)
End Sub

Public Sub insertPerformerGroupMembersCommandToArray(performerID As Long, memberCommand As String)
On Error GoTo ErrorHandler
    
    Dim lastIndex As Long
    
    If (Not performerMembersInGroupsArray) = True Then
        lastIndex = 0
    Else
        lastIndex = UBound(performerMembersInGroupsArray)
    End If
    
    If performerID > lastIndex Then ReDim Preserve performerMembersInGroupsArray(performerID)
    performerMembersInGroupsArray(performerID) = performerMembersInGroupsArray(performerID) & memberCommand & "|"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "insertPerformerGroupMembersCommandToArray: " & Err.Description & " " & Erl)
End Sub

Public Sub setJingleGroupArray()
On Error GoTo ErrorHandler
    
    Erase jingleGroupArray
    jingleGroupArray = getAngleArray_Structures("setJingleGroupArray", defTblSignalGroups, defSignalGroupsID, defSignalGroupsTitle)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setJingleGroupArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setJingleGroupRadioIDArray()
On Error GoTo ErrorHandler
    
    Erase jingleGroupRadioIDArray
    jingleGroupRadioIDArray = getAngleArrayLong_Structures("setJingleGroupRadioIDArray", defTblSignalGroups, defSignalGroupsID, defSignalGroupsOwnRadio)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCLXGroupRadioIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setJingleGroupDeletedArray()
On Error GoTo ErrorHandler
    
    Erase jingleGroupDeletedArray
    jingleGroupDeletedArray = getAngleArrayLong_Structures("setJingleGroupDeletedArray", defTblSignalGroups, defSignalGroupsID, defMetaDataForeignKeyTable_Deleted)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setJingleGroupDeletedArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setCLXGroupArray()
On Error GoTo ErrorHandler
    
    Erase clxGroupArray
    clxGroupArray = getAngleArray_Structures("setCLXGroupArray", defTblCLXGroups, defCLXGroupsID, defCLXGroupsTitle)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCLXGroupArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setCLXGroupRadioIDArray()
On Error GoTo ErrorHandler
    
    Erase clxGroupRadioIDArray
    clxGroupRadioIDArray = getAngleArrayLong_Structures("setCLXGroupRadioIDArray", defTblCLXGroups, defCLXGroupsID, defCLXGroupsOwnRadio)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCLXGroupRadioIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setCLXGroupDeletedArray()
On Error GoTo ErrorHandler
    
    Erase clxGroupDeletedArray
    clxGroupDeletedArray = getAngleArrayLong_Structures("setCLXGroupDeletedArray", defTblCLXGroups, defCLXGroupsID, defMetaDataForeignKeyTable_Deleted)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCLXGroupDeletedArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setExtIDArray_Songs()
On Error GoTo ErrorHandler
    
    Erase extIDArray_Songs
    extIDArray_Songs = getAngleArray_Main("setExtIDArray_Songs", defTblSong, def_00_DataID, def_00_ExtID)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setExtIDArray_Songs: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setExtIDArray_Jingles()
On Error GoTo ErrorHandler
    
    Erase extIDArray_Jingles
    extIDArray_Jingles = getAngleArray_Main("setExtIDArray_Jingles", defTblJingle, def_00_ID, def_00_ExtID)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setExtIDArray_Jingles: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsGroupArray()
On Error GoTo ErrorHandler
    
    Erase newsGroupArray
    newsGroupArray = getAngleArray_News("setNewsGroupArray", defTblNewsOptions, defNewsOptionsID, defNewsOptionsTitle)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsGroupArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsGroupPrefixArray()
On Error GoTo ErrorHandler
    
    Erase newsGroupPrefixArray
    newsGroupPrefixArray = getAngleArray_News("setNewsGroupPrefixArray", defTblNewsOptions, defNewsOptionsID, defNewsOptionsPrefix)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsGroupPrefixArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsGroupRadioIDArray()
On Error GoTo ErrorHandler
    
    Erase newsGroupRadioIDArray
    newsGroupRadioIDArray = getAngleArrayLong_News("setNewsGroupRadioIDArray", defTblNewsOptions, defNewsOptionsID, defNewsOptionsRadioID)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsGroupRadioIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsGroupVoiceGroupArray()
On Error GoTo ErrorHandler
    
    Erase newsGroupVoiceGroupArray
    newsGroupVoiceGroupArray = getAngleArrayLong_News("setNewsGroupVoiceGroupArray", defTblNewsOptions, defNewsOptionsID, defNewsOptionsVoiceGroupID)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsGroupVoiceGroupArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsGroupVoiceGroupInterviewArray()
On Error GoTo ErrorHandler
    
    Erase newsGroupVoiceGroupInterviewArray
    newsGroupVoiceGroupInterviewArray = getAngleArrayLong_News("setNewsGroupVoiceGroupInterviewArray", defTblNewsOptions, defNewsOptionsID, defNewsOptionsIntVoiceGroupID)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsGroupVoiceGroupInterviewArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsCategoryColorArray()
On Error GoTo ErrorHandler
    
    newsCatColorArray = getAngleArrayLong_News("CatColor", defTblNewsCategories, defNewsCategoryID, defNewsCategoryColor)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsCategoryColorArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsCategoryArray()
On Error GoTo ErrorHandler
    
    Erase newsCatArray
    newsCatArray = getAngleArray_News("CatArray", defTblNewsCategories, defNewsCategoryID, defNewsCategoryTitle)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCategoryArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setNewsCategoryGroupIDArray()
On Error GoTo ErrorHandler
    
    Erase newsCatGroupIDArray
    newsCatGroupIDArray = getAngleArrayLong_News("setNewsCategoryGroupIDArray", defTblNewsCategories, defNewsCategoryID, defNewsCategoryNewsGroupID)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewsCategoryGroupIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setSubCatArray()
On Error GoTo ErrorHandler
    
    Erase newsSubCatArray
    newsSubCatArray = getAngleArray_News("CatArray", defTblNewsSubCategories, defNewsSubCategoryID, defNewsSubCategoryTitle)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCategoryArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setSubCatMainCatIDArray()
On Error GoTo ErrorHandler
    
    Erase newsSubCatMainCatIDArray
    newsSubCatMainCatIDArray = getAngleArrayLong_News("CatArray", defTblNewsSubCategories, defNewsSubCategoryID, defNewsSubCategoryMainCategoryID)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSubCatMainCatIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupArray
    voiceGroupArray = getAngleArray_Structures("voicegroups", defTblVoiceGroups, defVoiceGroupsID, defVoiceGroupsTitle)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupRadioIDArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupRadioIDArray
    voiceGroupRadioIDArray = getAngleArrayLong_Structures("voicegroups", defTblVoiceGroups, defVoiceGroupsID, defVoiceGroupsOwnRadio)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupRadioIDArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupDeletedArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupDeletedArray
    voiceGroupDeletedArray = getAngleArrayLong_Structures("setVoiceGroupDeletedArray", defTblVoiceGroups, defCLXGroupsID, defMetaDataForeignKeyTable_Deleted)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupDeletedArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupMinQuotaArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupMinQuotaArray
    voiceGroupMinQuotaArray = getAngleArrayLong_Structures("voiceGroupMinQuotaArray", defTblVoiceGroups, defVoiceGroupsID, defVoiceGroupsMinQuota)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupMinQuotaArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupMaxQuotaArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupMaxQuotaArray
    voiceGroupMaxQuotaArray = getAngleArrayLong_Structures("voiceGroupMaxQuotaArray", defTblVoiceGroups, defVoiceGroupsID, defVoiceGroupsMaxQuota)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupMaxQuotaArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupNotifyIsOnArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupNotifyIsOnArray
    voiceGroupNotifyIsOnArray = getAngleArrayLong_Structures("voiceGroupNotifyIsOnArray", defTblVoiceGroups, defVoiceGroupsID, defVoiceGroupsNotifyIsOn)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupNotifyIsOnArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setVoiceGroupNotifyUserIDArray()
On Error GoTo ErrorHandler
    
    Erase voiceGroupNotifyUserIDArray
    voiceGroupNotifyUserIDArray = getAngleArrayLong_Structures("setVoiceGroupNotifyUserIDArray", defTblVoiceGroups, defVoiceGroupsID, defVoiceGroupsNotifyRecipientUser)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setVoiceGroupNotifyUserIDArray: " & Err.Number & "  " & Err.Description)
End Sub


Public Function getThisRadioTitle(ID As Long) As String
On Error GoTo ErrorHandler

    getThisRadioTitle = getAvailableElementString(radioTitleArray(), ID)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisRadioTitle: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisRadio(ID As Long) As String
On Error GoTo ErrorHandler
    
    getThisRadio = getAvailableElementString(radioArray(), ID)

Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector getThisRadio: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisRadioHost(ID As Integer) As String
On Error GoTo ErrorHandler
    
    getThisRadioHost = radioHostArray(ID)

Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector getThisRadioHost: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisRadioPort(ID As Integer) As String
On Error GoTo ErrorHandler
    
    getThisRadioPort = radioPortArray(ID)

Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector getThisRadioPort: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisRadioTitleWithAllRadio(ID As Long) As String
On Error GoTo ErrorHandler
    
    Dim radioShTitle As String
    
    If (Not radioTitleArray) = True Then
        Exit Function
    End If
    
    If ID = 0 Then
        getThisRadioTitleWithAllRadio = "minden állomás"
        Exit Function
    End If
    
    radioShTitle = getAvailableElementString(radioTitleArray(), CLng(ID))
    
    If Len(radioShTitle) > 0 Then
        getThisRadioTitleWithAllRadio = radioShTitle
    Else
        If programIsLoaded = True Then
            Call ErrorLogWrite("CATCH-ERR", "A rádió adatai nem találhatók: ID=" & ID)
        Else
            'Call ErrorLogWrite("ERR", "A rádió adatai nem találhatók: ID=" & ID)
        End If
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisRadioTitleWithAllRadio: " & Err.Number)
End Function


Public Function getThisUser(ID As Long) As String
On Error GoTo ErrorHandler
    
    If ID > 0 Then
        
        getThisUser = getAvailableElementString(userArray(), ID)
    Else
        getThisUser = "System administrator"
    End If
    
    'AdminWrite getThisUser
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisUser: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisCLXGroup(ID As Long) As String
On Error GoTo ErrorHandler
    
    getThisCLXGroup = getAvailableElementString(clxGroupArray, ID)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisCLXGroup: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisVoiceGroup(ID As Long) As String
On Error GoTo ErrorHandler
    
    getThisVoiceGroup = getAvailableElementString(voiceGroupArray, ID)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisVoiceGroup: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisNewsGroup(ID As Long) As String
On Error GoTo ErrorHandler
    
    getThisNewsGroup = getAvailableElementString(newsGroupArray, ID)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisNewsGroup: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisNewsCategory(ID As Long) As String
On Error GoTo ErrorHandler
    
    getThisNewsCategory = getAvailableElementString(newsCatArray(), ID)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisNewsCategory: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisNewsCatColor(ID As Long) As Long
On Error GoTo ErrorHandler
    
    getThisNewsCatColor = getAvailableElementLong(newsCatColorArray(), ID)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisNewsCatColor: " & Err.Number & "  " & Err.Description)
End Function

Public Function getThisSubCategory(ID As Long) As String
On Error GoTo ErrorHandler
    
    getThisSubCategory = getAvailableElementString(newsSubCatArray(), ID)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisSubCategory: " & Err.Number & "  " & Err.Description)
End Function

Public Sub SelectItemDataInDBCombo(DataCombo As DataCombo, ID As Long)
On Error GoTo ErrorHandler
    
    DataCombo.BoundText = ""
    DataCombo.BoundText = ID
    DataCombo.Refresh

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectItemDataInDBCombo: " & Err.Number & "  " & Err.Description)
End Sub

'Public Sub SelectItemDataInDBCombo(DataCombo As DataCombo, ID As Long)
'On Error GoTo ErrorHandler
'
'    With DataCombo
'        If ID > 0 Then
'            .BoundText = ""
'            .BoundText = ID
'            .Refresh
'        Else
'            .BoundText = 0
'            .text = sysCaptions_common_expression(6)
'            .Refresh
'        End If
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "SelectItemDataInDBCombo: " & Err.Number & "  " & Err.description)
'End Sub


Public Function getDataCBO_ID(cbo As DataCombo) As Long
On Error GoTo ErrorHandler
    
    If IsNumeric(cbo.BoundText) Then
        getDataCBO_ID = cbo.BoundText
    Else: getDataCBO_ID = 0
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getDataCBO_ID: " & Err.Number & "  " & Err.Description)
End Function

Public Function getAngleArray_News(callerIS As String, angleTable As String, IDfield As String, titleField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLNews 'frm42NETDatabase.conSQLNews
    If checkSQLDatabase("news") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLNews, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = Format(rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_News = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_News: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "news", False
    getAngleArray_News = angleArray
End Function

Public Function getAngleArrayLong_News(callerIS As String, angleTable As String, IDfield As String, longField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As Long
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLNews 'frm42NETDatabase.conSQLNews
    If checkSQLDatabase("news") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLNews, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = checkLongNumeric(Format(rs(longField)))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArrayLong_News = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArrayLong_News: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "news", False
    getAngleArrayLong_News = angleArray
End Function

Public Function getAngleArray_Query_News(callerIS As String, angleTable As String, IDfield As String, titleField As String, query As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLNews 'frm42NETDatabase.conSQLNews
    If checkSQLDatabase("news") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLNews, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = Format(rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_Query_News = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_Query_News: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "news", False
    getAngleArray_Query_News = angleArray
End Function

Public Function getAngleArrayLong_Structures(callerIS As String, angleTable As String, IDfield As String, longField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As Long
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = checkLongNumeric(Format(rs(longField)))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArrayLong_Structures = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArrayLong_Structures: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
    getAngleArrayLong_Structures = angleArray
End Function

Public Function getAngleArray_Structures(callerIS As String, angleTable As String, IDfield As String, titleField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = Format(rs(titleField))
            
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_Structures = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_Structures: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
    getAngleArray_Structures = angleArray
End Function

Public Function getAngleArray_Main(callerIS As String, angleTable As String, IDfield As String, titleField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check  frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT " & IDfield & ", " & titleField & " FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = Format(rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_Main = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_Main: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
    getAngleArray_Main = angleArray
End Function

Public Function getAngleArray_Main_Long(callerIS As String, angleTable As String, IDfield As String, titleField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As Long
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check  frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = checkLongNumeric("" & rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_Main_Long = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_Main_Long: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
    getAngleArray_Main_Long = angleArray
End Function

Public Function getAngleArray_WithQuery_Main(callerIS As String, IDfield As String, titleField As String, angleQuery As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    If checkSQLDatabase("songs") = False Then
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open angleQuery, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = Format(rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_WithQuery_Main = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_WithQuery_Main: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
    getAngleArray_WithQuery_Main = angleArray
End Function

Public Function getAngleArray_Player(callerIS As String, angleTable As String, IDfield As String, titleField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    '***************************************************************************************
    '*** used same database as main (temporary till solve local cashing
    '***************************************************************************************
    
    ' check  frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = Format(rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_Player = angleArray

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAngleArray_Player: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
    getAngleArray_Player = angleArray
    Resume ExitFromFunction
End Function

Public Function setFlexRecordset_Main(callerIS As String, query As String, grid As MSHFlexGrid) As Long
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim lCol As Integer
    
    ' check  frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
     
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    With grid
        .Redraw = False
10        If rs.RecordCount > 0 Then
20            rs.MoveFirst
30            Set .DataSource = rs
40        Else
50            .Rows = 2
70            For lCol = 0 To .Cols - 1
80                grid.TextMatrix(1, lCol) = ""
90            Next lCol
110        End If
        .Redraw = True
    End With
        
    setFlexRecordset_Main = rs.RecordCount
        
    rs.close
    Set rs = Nothing
        
ExitFromFunction:
        Exit Function
ErrorHandler:
    'Debug.Print "lCol: " & lCol & " " & grid.Rows - 1 & " " & grid.Cols - 1
    
    Call ErrorLogWrite("ERR", "setFlexRecordset_Main " & callerIS & " " & Err.Number & " " & Err.Description & " " & Erl)
    grid.Redraw = True
    Set rs = Nothing
    CloseConnection "songs", False
    Resume ExitFromFunction
End Function

Public Function setFlexRecordset_Structures(callerIS As String, query As String, grid As MSHFlexGrid) As Long
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim lCol As Integer
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
  
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
     
    With grid
        .Redraw = False
            
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Set .DataSource = rs
        Else
            'grid.Clear
            .Rows = 2
            For lCol = 0 To .Cols - 1
                .TextMatrix(1, lCol) = ""
            Next lCol
        End If
        .Redraw = True
    End With
        
    setFlexRecordset_Structures = rs.RecordCount
        
    rs.close
    Set rs = Nothing
        
ExitFromFunction:
        Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setFlexRecordset_Structures " & callerIS & " " & Err.Number & " " & Err.Description & " " & Erl)
    grid.Redraw = True
    Set rs = Nothing
    CloseConnection "structure", False
    Resume ExitFromFunction
End Function

Public Function setFlexRecordset_Player(callerIS As String, query As String, grid As MSHFlexGrid) As Long
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim lCol As Integer
    
    '***************************************************************************************
    '*** used same database as main (temporary till solve local cashing
    '***************************************************************************************
    ' check  frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    With grid
        .Redraw = False
            
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Set .DataSource = rs
        Else
            'grid.Clear
            .Rows = 2
            For lCol = 0 To .Cols - 1
                .TextMatrix(1, lCol) = ""
            Next lCol
        End If
        .Redraw = True
    End With
        
    setFlexRecordset_Player = rs.RecordCount
        
    rs.close
    Set rs = Nothing
        
ExitFromFunction:
        Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setFlexRecordset_Player " & callerIS & " " & Err.Number & " " & Err.Description & " " & Erl)
    grid.Redraw = True
    Set rs = Nothing
    CloseConnection "songs", False
    Resume ExitFromFunction
End Function
