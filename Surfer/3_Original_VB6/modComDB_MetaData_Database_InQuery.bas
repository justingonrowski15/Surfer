Attribute VB_Name = "modComDB_MetaData_Database_InQuery"
Option Explicit

Public Function songFlxQuery_PlaylistEditor(Optional searchFormQuery As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
        query = "select " & def_00_Title & " AS TIF" _
                          & ", " & def_00_Title & " AS fk2" _
                          & ", " & def_00_Title & " AS fk3" _
                          & ", " & def_00_ID _
                          & ", " & def_00_DataID _
                          & ", " & def_00_Perf1ID _
                          & ", " & def_00_Perf2ID _
                          & ", " & def_07_StartCue _
                          & ", " & def_07_Intro1 _
                          & ", " & def_07_Intro2 & ", " & def_07_Intro3 & ", " & def_07_FadeCue _
                          & ", " & def_07_NextCue _
                          & ", " & def_07_EndCue _
                          & ", " & def_00_MSLength _
                          & ", " & def_03_RecordDate & ", " & def_03_RecordUser & ", " & def_03_RecordModifyUser _
                          & ", " & def_07_PrimCat & ", " & def_00_Year & ", " & def_00_Language & ", " & def_07_NoPlay & ", " & def_07_Style _
                          & ", " & def_07_Tempo & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_07_OpeningMode & ", " & def_07_ClosingMode _
                          & ", " & def_07_Fit & ", " & def_07_Bpm _
                          & ", " & def_00_Media & ", " & def_00_Publisher _
                          & ", " & def_00_Author1 & ", " & def_00_Author2 & ", " & def_00_Author3 _
                          & ", " & def_00_Volume _
                          & ", " & def_07_LoopStart & ", " & def_07_LoopEnd & ", " & def_07_HookStart & ", " & def_07_HookEnd _
                          & ", " & def_07_HighCat & ", " & def_03_DataCreationDate & ", " & def_03_DataModifyDate & ", " & def_00_PerfRole & ", " & def_07_FilterCommand & ", " & def_00_ExtID & ", " & def_00_AdditPerformers & ", " & def_00_Version & ", " & def_01_Description & ", " & def_01_ShortInfo & ", " & def_00_MediaTrackOrder & ", " & def_07_PowerIntroID & ", " & def_07_PowerIntroPos & ", " & def_07_PowerIntroDuck & ", " & def_07_PowerIntroTitle _
                          & ", " & def_00_Perf3ID & ", " & def_00_CollabMode _
                          & " From " & defTblSong
                          
        query = query & " WHERE " & def_00_ID & " > 0"
        
        'by selection, must retrieve all records
        If searchFormQuery <> "SELECTOR" Then
            query = query & CreateInQuery_Songs
            
            If Len(searchFormQuery) > 0 Then query = query & searchFormQuery
            'If Len(QUERY_songCategory_ITEM_VIS) > 0 Then query = query & " AND " & def_07_PrimCat & " NOT IN (" & QUERY_songCategory_ITEM_VIS & ")"
        End If
        
        query = query & " Order By " & def_00_ID & " DESC"
        
                          
    songFlxQuery_PlaylistEditor = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options songFlxQuery_PlaylistEditor " & Err.Number & "  " & Err.Description)
End Function

Public Function songFlxSearchedQuery_PlaylistEditor(searchString As String)
On Error GoTo ErrorHandler
    
    Dim query As String
        
        query = "select " & def_00_Title & " AS TIF" _
                          & ", " & def_00_Title & " AS fk1" _
                          & ", " & def_00_Title & " AS fk2" _
                          & ", " & def_00_ID _
                          & ", " & def_00_DataID _
                          & ", " & def_00_Perf1ID _
                          & ", " & def_00_Perf2ID _
                          & ", " & def_07_StartCue _
                          & ", " & def_07_Intro1 & ", " & def_07_Intro2 & ", " & def_07_Intro3 & ", " & def_07_FadeCue _
                          & ", " & def_07_NextCue & ", " & def_07_EndCue _
                          & ", " & def_00_MSLength _
                          & ", " & def_03_RecordDate & ", " & def_03_RecordUser & ", " & def_03_RecordModifyUser _
                          & ", " & def_07_PrimCat & ", " & def_00_Year & ", " & def_00_Language & ", " & def_07_NoPlay & ", " & def_07_Style _
                          & ", " & def_07_Tempo & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_07_OpeningMode & ", " & def_07_ClosingMode _
                          & ", " & def_07_Fit & ", " & def_07_Bpm _
                          & ", " & def_00_Media & ", " & def_00_Publisher _
                          & ", " & def_00_Author1 & ", " & def_00_Author2 & ", " & def_00_Author3 _
                          & ", " & def_00_Volume _
                          & ", " & def_07_LoopStart & ", " & def_07_LoopEnd & ", " & def_07_HookStart & ", " & def_07_HookEnd _
                          & ", " & def_07_HighCat & ", " & def_03_DataCreationDate & ", " & def_03_DataModifyDate & ", " & def_00_PerfRole & ", " & def_07_FilterCommand & ", " & def_00_ExtID & ", " & def_00_AdditPerformers & ", " & def_00_Version & ", " & def_01_Description & ", " & def_01_ShortInfo & ", " & def_00_MediaTrackOrder & ", " & def_07_PowerIntroID & ", " & def_07_PowerIntroPos & ", " & def_07_PowerIntroDuck & ", " & def_07_PowerIntroTitle _
                          & ", " & def_00_Perf3ID & ", " & def_00_CollabMode _
                          & " From " & defTblSong
                          
            query = query & " WHERE " & def_00_ID & " > 0 "
            query = query & CreateInQuery_Songs
            query = query & searchString
            'query = query & " AND (" & def_00_RadioID & " = " & metaDataRadioOwnerIsMain & " OR " & def_00_RadioID & " = 0)"
            'If Len(QUERY_songCategory_ITEM_VIS) > 0 Then query = query & " AND " & def_07_PrimCat & " NOT IN (" & QUERY_songCategory_ITEM_VIS & ")"
                          
            query = query & " Order By " & def_00_ID & " DESC"
                          
    songFlxSearchedQuery_PlaylistEditor = query

Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "Options songFlxSearchedQuery_PlaylistEditor " & Err.Number & "  " & Err.Description)
End Function

Public Function voiceQueryPlaylistEditor(ID As Long, pattern As String, itemCount As Integer, createdFrom As Long, createdTo As Long, selTable As String, Optional searchFormQuery As String) As String
On Error GoTo ErrorHandler

    Dim query As String
    
    
    query = "select top " & itemCount & " " & def_00_Title & " AS Voice" _
            & ", " & def_00_Title & " AS Hossz" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_00_ID & " AS itsID" _
            & ", " & def_00_MSLength & " AS isTaken" _
            & ", " & def_00_Volume & " AS itsvolume" _
            & ", " & def_03_RecordDate & " AS itcreated" _
            & ", " & def_03_RecordModifyDate & " AS itupdated" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & " From " & selTable
            
            query = query & " Where " & def_00_ID & " > 0"
            
            If ID > 0 Then
                query = query & " AND " & def_00_VoiceGroup & " = " & ID
            Else
                query = query & CreateInQuery_Voices
            End If
            
            If pattern <> "" Then query = query & " AND " & def_00_Title & " Like '%" & pattern & "%'"
            
            If createdFrom > 0 Or createdTo > 0 Then
                query = query & " AND  " & def_03_RecordDate & " >= " & createdFrom
                query = query & " AND  " & def_03_RecordDate & " <= " & createdTo
            End If
            
            If Len(searchFormQuery) > 0 Then query = query & searchFormQuery
                      
            query = query & " Order By " & def_00_ID & " DESC"
     
    voiceQueryPlaylistEditor = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQueryPlaylistEditor: " & Err.Number & "  " & Err.Description)
End Function

Public Function voiceQuerySimpleCLX(groupID As Long, itemCount As Integer)
On Error GoTo ErrorHandler

    Dim query As String
    
    If itemCount < 10 Then itemCount = 50
    
    query = "select top " & itemCount & " " & def_00_Title & " AS Voice" _
            & ", " & def_00_Title & " AS fk2" _
            & ", " & def_00_ID & "" _
            & ", " & def_00_MSLength _
            & ", " & def_03_RecordModifyDate & " AS fk3" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & " From " & defTblVoice
            
            query = query & " Where " & def_00_ID & " > 0"
            
            If groupID > 0 Then
                query = query & " AND " & def_00_VoiceGroup & " = " & groupID
            Else
                query = query & CreateInQuery_Voices
            End If
            
            query = query & " Order By " & def_00_ID & " DESC"
    
    voiceQuerySimpleCLX = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQuerySimpleCLX: " & Err.Number)
End Function


Public Function CreateInQuery_Songs() As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim inQuery As String
    
    inQuery = QUERY_IN_AllEnabledAndNotDeleted(0) & QUERY_IN_NonCategorized(0)
    
    inQuery = Trim$(inQuery)
    
    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    If Len(inQuery) > 0 Then
        query = " AND " & def_07_PrimCat & " IN (" & inQuery & ")"
    Else
        query = query & " AND " & def_07_PrimCat & " = 999999" ' impossible value
    End If
    
    CreateInQuery_Songs = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options CreateInQuery_Songs " & Err.Number & "  " & Err.Description)
End Function

Public Function CreateInQuery_SongsNonCategorized() As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim inQuery As String
    
    inQuery = QUERY_IN_NonCategorized(0)
    
    inQuery = Trim$(inQuery)
    
    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    If Len(inQuery) > 0 Then
        query = " AND " & def_07_PrimCat & " IN (" & inQuery & ")"
    Else
        query = query & " AND " & def_07_PrimCat & " = 999999" ' impossible value
    End If
    
    CreateInQuery_SongsNonCategorized = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options CreateInQuery_SongsNonCategorized " & Err.Number & "  " & Err.Description)
End Function

Public Function CreateInQuery_Jingles() As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim inQuery As String
    
    inQuery = QUERY_IN_AllEnabledAndNotDeleted(2) & QUERY_IN_NonCategorized(2)
    inQuery = Trim$(inQuery)
    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    If Len(inQuery) > 0 Then
        query = " AND " & def_00_JingleGroup & " IN (" & inQuery & ")"
    Else
        query = query & " AND " & def_00_JingleGroup & " = 999999" ' impossible value
    End If
    
    CreateInQuery_Jingles = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options CreateInQuery_Jingles " & Err.Number & "  " & Err.Description)
End Function

Public Function CreateInQuery_Clx() As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim inQuery As String
    
    inQuery = QUERY_IN_AllEnabledAndNotDeleted(3) & QUERY_IN_NonCategorized(3)
    inQuery = Trim$(inQuery)
    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    If Len(inQuery) > 0 Then
        query = " AND " & defCLXCompGroupID & " IN (" & inQuery & ")"
    Else
        query = query & " AND " & defCLXCompGroupID & " = 999999" ' impossible value
    End If
    
    CreateInQuery_Clx = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options CreateInQuery_Clx " & Err.Number & "  " & Err.Description)
End Function

Public Function CreateInQuery_Voices() As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim inQuery As String
    
    inQuery = QUERY_IN_AllEnabledAndNotDeleted(4) & QUERY_IN_NonCategorized(4)
    inQuery = Trim$(inQuery)
    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    If Len(inQuery) > 0 Then
        query = " AND " & def_00_VoiceGroup & " IN (" & inQuery & ")"
    Else
        query = query & " AND " & def_00_VoiceGroup & " = 999999" ' impossible value
    End If
    
    CreateInQuery_Voices = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options CreateInQuery_Voices " & Err.Number & "  " & Err.Description)
End Function


Public Function QUERY_IN_AllEnabledAndNotDeleted(ByVal ssIndex As Integer) As String
10    On Error GoTo ErrorHandler
          
          Dim G As Long
          Dim inQuery As String
          
20        Select Case ssIndex
              Case 0 '"D"
30                If (Not songCategoryArray()) = True Then Exit Function
                  
40                For G = LBound(songCategoryArray) To UBound(songCategoryArray)
50                    If G > 0 Then
60                        If songCategoryArray_ITEM_VIS(G) = True Then
70                            If songCategoryDeletedArray(G) = 0 And _
                                      Len(getAvailableElementString(songCategoryArray, G)) > 0 And _
                                      getAvailableElementBoolean(radioArray_VIS, songCategoryRadioIDArray(G)) = True Then
                                  
80                                inQuery = inQuery & G & ", "
90                            End If
100                       End If
110                   End If
120               Next G
                  
130           Case 2 '"S"
140               If (Not jingleGroupArray()) = True Then Exit Function
                  
150               For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
160                   If G > 0 Then
170                       If jingleGroupArray_ITEM_VIS(G) = True Then
180                           If jingleGroupDeletedArray(G) = 0 And _
                                      Len(getAvailableElementString(jingleGroupArray, G)) > 0 And _
                                      getAvailableElementBoolean(radioArray_VIS, jingleGroupRadioIDArray(G)) = True Then
                                  
190                               inQuery = inQuery & G & ", "
200                           End If
210                       End If
220                   End If
230               Next G
              
240           Case 3 '"C"
250               If (Not clxGroupArray()) = True Then Exit Function
                  
260               For G = LBound(clxGroupArray) To UBound(clxGroupArray)
270                   If G > 0 Then
280                       If clxGroupArray_ITEM_VIS(G) = True Then
290                           If clxGroupDeletedArray(G) = 0 And _
                                      Len(getAvailableElementString(clxGroupArray, G)) > 0 And _
                                      getAvailableElementBoolean(radioArray_VIS, clxGroupRadioIDArray(G)) = True Then
                                  
300                               inQuery = inQuery & G & ", "
310                           End If
320                       End If
330                   End If
340               Next G
                  
350           Case 4 '"V"
360               If (Not voiceGroupArray()) = True Then Exit Function
                  
370               For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
380                   If G > 0 Then
390                       If voiceGroupArray_ITEM_VIS(G) = True Then
400                           If voiceGroupDeletedArray(G) = 0 And _
                                      Len(getAvailableElementString(voiceGroupArray, G)) > 0 And _
                                      getAvailableElementBoolean(radioArray_VIS, voiceGroupRadioIDArray(G)) = True Then
                                  
410                               inQuery = inQuery & G & ", "
420                           End If
430                       End If
440                   End If
450               Next G
                  
460       End Select
          
470       QUERY_IN_AllEnabledAndNotDeleted = inQuery
          
480   Exit Function
ErrorHandler:
490       Call ErrorLogWrite("ERR", "QUERY_IN_AllEnabledAndNotDeleted: " & Err.Description & " " & Erl)
End Function

Public Function QUERY_IN_EnabledInRadio(ByVal ssIndex As Integer, selRadioID As Long) As String
On Error GoTo ErrorHandler
    
    Dim G As Long
    Dim inQuery As String
    
    Select Case ssIndex
        Case 0 '"D"
            If (Not songCategoryArray()) = True Then Exit Function
            
            If getNrOfRadios = 1 Then
                For G = LBound(songCategoryArray) To UBound(songCategoryArray)
                    
                    If G > 0 Then
                        If songCategoryDeletedArray(G) = 0 And _
                                        (songCategoryArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            Else
                For G = LBound(songCategoryArray) To UBound(songCategoryArray)
                    
                    If G > 0 Then
                        If songCategoryDeletedArray(G) = 0 And _
                                        (songCategoryRadioIDArray(G) = selRadioID) And _
                                        (songCategoryArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            End If
            
        Case 2 '"S"
            If (Not jingleGroupArray()) = True Then Exit Function
            
            If getNrOfRadios = 1 Then
                For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
                    
                    If G > 0 Then
                        If jingleGroupDeletedArray(G) = 0 And _
                                        (jingleGroupArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            Else
                For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
                    
                    If G > 0 Then
                        If jingleGroupDeletedArray(G) = 0 And _
                                        (jingleGroupRadioIDArray(G) = selRadioID) And _
                                        (jingleGroupArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            End If
        
        Case 3 '"C"
            If (Not clxGroupArray()) = True Then Exit Function
            
            If getNrOfRadios = 1 Then
                For G = LBound(clxGroupArray) To UBound(clxGroupArray)
                    
                    If G > 0 Then
                        If clxGroupDeletedArray(G) = 0 And _
                                        (clxGroupArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            Else
                For G = LBound(clxGroupArray) To UBound(clxGroupArray)
                    
                    If G > 0 Then
                        If clxGroupDeletedArray(G) = 0 And _
                                        (clxGroupRadioIDArray(G) = selRadioID) And _
                                        (clxGroupArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            End If
            
        Case 4 '"V"
            If (Not voiceGroupArray()) = True Then Exit Function
            
            If getNrOfRadios = 1 Then
                For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
                    
                    If G > 0 Then
                        If voiceGroupDeletedArray(G) = 0 And _
                                        (voiceGroupArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            Else
                For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
                    
                    If G > 0 Then
                        If voiceGroupDeletedArray(G) = 0 And _
                                        (voiceGroupRadioIDArray(G) = selRadioID) And _
                                        (voiceGroupArray_ITEM_VIS(G) = True) Then
                                        
                            inQuery = inQuery & G & ", "
                        End If
                    End If
                Next G
            End If
            
    End Select
        
    QUERY_IN_EnabledInRadio = inQuery
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "QUERY_IN_EnabledInRadio: " & Err.Description)
End Function

Public Function QUERY_IN_NonCategorized(ByVal ssIndex As Integer) As String
10    On Error GoTo ErrorHandler
          
          Dim G As Long
          Dim inQuery As String
          
          
20        Select Case ssIndex
              Case 0 '"D"
30                If (Not songCategoryArray()) = True Then Exit Function
                  
40                If songCategoryArray_ITEM_VIS(0) = False Then Exit Function
                  
50                For G = 0 To LBound(songCategoryArray) - 1
60                    inQuery = "0, "
70                Next G
                  
80                For G = LBound(songCategoryArray) To UBound(songCategoryArray)
90                    If songCategoryDeletedArray(G) > 0 Or Len(getAvailableElementString(songCategoryArray, G)) = 0 Then
100                       inQuery = inQuery & G & ", "
110                   End If
120               Next G
                   
130           Case 2
140               If (Not jingleGroupArray()) = True Then Exit Function
                  
150               If jingleGroupArray_ITEM_VIS(0) = False Then Exit Function
                  
160               For G = 0 To LBound(jingleGroupArray) - 1
170                   inQuery = "0, "
180               Next G
                  
190               For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
200                   If jingleGroupDeletedArray(G) > 0 Or Len(getAvailableElementString(jingleGroupArray, G)) = 0 Then
210                       inQuery = inQuery & G & ", "
220                   End If
230               Next G
              
240           Case 3
250               If (Not clxGroupArray()) = True Then Exit Function
                  
260               If clxGroupArray_ITEM_VIS(0) = False Then Exit Function
                  
270               For G = 0 To LBound(clxGroupArray) - 1
280                   inQuery = "0, "
290               Next G
                  
300               For G = LBound(clxGroupArray) To UBound(clxGroupArray)
310                   If clxGroupDeletedArray(G) > 0 Or Len(getAvailableElementString(clxGroupArray, G)) = 0 Then
320                       inQuery = inQuery & G & ", "
330                   End If
340               Next G
                  
350           Case 4
360               If (Not voiceGroupArray()) = True Then Exit Function
                  
370               If voiceGroupArray_ITEM_VIS(0) = False Then Exit Function
                  
380               For G = 0 To LBound(voiceGroupArray) - 1
390                   inQuery = "0, "
400               Next G
                  
410               For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
420                   If voiceGroupDeletedArray(G) > 0 Or Len(getAvailableElementString(voiceGroupArray, G)) = 0 Then
430                       inQuery = inQuery & G & ", "
440                   End If
450               Next G
460       End Select
           
470       QUERY_IN_NonCategorized = inQuery
          
480   Exit Function
ErrorHandler:
490       Call ErrorLogWrite("ERR", "QUERY_IN_NonCategorized: " & Err.Description & " " & Erl)
End Function


