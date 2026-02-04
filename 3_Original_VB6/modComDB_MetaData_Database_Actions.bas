Attribute VB_Name = "modComDB_MetaData_Database_Actions"
Option Explicit


'************************************************************************************************************
'************************************************************************************************************
'*** INSERT RECORD
'************************************************************************************************************
'************************************************************************************************************
Public Function AddNewVoiceToDatabase(title As String, length As Long, groupID As Long, validFrom As Long, validTo As Long) As Long
On Error GoTo ErrorHandler

ErrorExiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "AddNewVoiceToDatabase: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Function

Public Function AddNewMetaDataSongData(ByVal callerIS As String, _
                                      ByVal selTable As String, _
                                      ByVal selIDField As String, _
                                      ByVal selTitleField As String, _
                                      ByVal newValue As String) As Long
10    On Error GoTo ErrorHandler
          
          Dim recordID As Long
          Dim rs As ADODB.Recordset
          
          ' check frm42NETDatabase.conSQLSongs
20        If checkSQLDatabase("songs") = False Then
30            Set rs = Nothing
40            Exit Function
50        End If
          
60        Set rs = New ADODB.Recordset
70        rs.CursorLocation = adUseServer
          
80        rs.Open selTable, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
90        rs.AddNew
100       rs(selTitleField) = setDatabaseTextFieldNews(newValue, 0)
          
          ' explicit things !!!
          ' performer
110       Select Case selTable
              Case defTblMetaDataPerformer
120               rs(defSongPerfSelected) = 0
130               rs(defSongPerfOntheAir) = 0
140               rs(defSongPerfOntheAirTime) = 0
                  
150               rs(defSongPerfWebID) = 0
160               rs(defSongPerfElse01) = 0
170               rs(defSongPerfElse02) = 0
180               rs(defSongPerfGroup) = 0
190               rs(defMetaDataForeignKeyTable_SourceIS) = 0
                  
                  
                  
200           Case defTblMetaDataPerformerGroup
210               rs("else01") = 0
220               rs("else02") = 0
230               rs("else03") = " "
240               rs("else04") = " "
250               rs("comment") = " "
260               rs(defMetaDataForeignKeyTable_SourceIS) = 0
              
270           Case defTblMetaDataAuthor
280               rs(defSongAuthWebID) = 0
290               rs(defSongAuthElse01) = 0
300               rs(defSongAuthElse02) = 0
310               rs(defMetaDataForeignKeyTable_SourceIS) = 0
          
320           Case defTblMetaDataSongCategory
330               rs(defSongCategoryMaxFreq) = 0
340               rs(defSongCategoryMaxFreqPerformer) = 0
350               rs(defSongCategoryHourDifference) = 0
360               rs(defSongCategoryColor) = 0
370               rs(defSongCategoryElse02) = 0
380               rs(defSongCategoryMaxnum) = 0
                  
390               rs(defMetaDataForeignKeyTable_Deleted) = 0
400               rs(defMetaDataForeignKeyTable_DeletedUser) = 0
410               rs(defMetaDataForeignKeyTable_DeletedComputer) = ""
420               rs(defMetaDataForeignKeyTable_DeletedInfo) = ""
                  
430               rs(defMetaDataForeignKeyTable_SourceIS) = 0
              
440           Case defTblMetaDataMedia
450               rs(defSongMediaTableType) = 0
460               rs(defSongMediaPerformer1) = 0
470               rs(defSongMediaPerformer2) = 0
480               rs(defSongMediaYear) = 0
490               rs(defSongMediaPublisher) = 0
500               rs(defSongMediaWebID) = 0
510               rs(defSongMediaElse01) = 0
520               rs(defSongMediaElse02) = 0
530               rs(defMetaDataForeignKeyTable_SourceIS) = 0
                  
540           Case defTblMetaDataPublisher
550               rs(defSongPublWebID) = 0
560               rs(defSongPublElse01) = 0
570               rs(defSongPublElse02) = 0
580               rs(defMetaDataForeignKeyTable_SourceIS) = 0
                  
590       End Select
          
600       rs.update
610       recordID = rs(selIDField)
          
          
620       rs.close
630       Set rs = Nothing
          
640       If selTable = defTblMetaDataSongCategory Then
650           Call WriteDatabaseUpdated("uac")
660           modifyPermissionCommandOnCreatingNewCategory "D", recordID
670       End If
          
680       Call WriteDatabaseUpdated("songs")
          
690       AddNewMetaDataSongData = recordID
          
ErrorExiting:
700       Exit Function
ErrorHandler:
710       Call ErrorLogWrite("ERR", "AddNewMetaDataSongData: " & Err.Number & "  " & Err.Description & Erl)
720       Set rs = Nothing
730       CloseConnection "songs", False
740       Resume ErrorExiting
End Function

Public Function UpdtateMetaDataSongData(table As String, IDfield As String, textField As String, newText As String, ID As Long) As Long
On Error GoTo ErrorHandler
    
    Dim updateQuery As String
    
    If checkSQLDatabase("songs") = False Then
        Exit Function
    End If
    
    updateQuery = "UPDATE " & table & " SET " & textField & "= '" & Replace(newText, "'", "chr(39)") & "' WHERE " & IDfield & " = " & ID
       
    frm42NETDatabase.conSQLSongs.Execute updateQuery
    
    UpdtateMetaDataSongData = 1

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options UpdtateMetaDataSongData: " & Err.Number & "  " & Err.Description)
    CloseConnection "songs", False
End Function

Public Sub recordDelete_Songs(table As String, IDfield As String, ID As Long)
On Error GoTo ErrorHandler
    
    Dim updateQuery As String
    
    ' check frm42netdatabase.conSQLsongs
    If checkSQLDatabase("songs") = False Then
        Exit Sub
    End If
    
    updateQuery = "DELETE FROM " & table & " WHERE " & IDfield & " = " & ID
    frm42NETDatabase.conSQLSongs.Execute updateQuery

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options recordDelete_Main: " & Err.Number & "  " & Err.Description & "  " & Erl)
    CloseConnection "songs", False
End Sub

Public Function AddNewMetaDataForeignData(callerIS As String) As Long
On Error GoTo ErrorHandler
    
    Dim recordID As Long
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    
    
    With frm42MetaData
        Select Case callerIS
            ' 00_basic
'            Case "00_TitleType"
'                rs.Open defTblMetaDataTitleType, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
'                rs.AddNew
'                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_00.text, 0)
            
            ' 01_contents
            Case "01_Genre"
                rs.Open defTblMetaDataGenre, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_01.text, 0)
            
            ' 02_msm
            Case "02_Contributor"
                rs.Open defTblMetaDataContributor, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_02.text, 0)
            
            ' 03_production
            Case "03_Source"
                rs.Open defTblMetaDataSource, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_03.text, 0)
            Case "03_SourceHolder"
                rs.Open defTblMetaDataSourceHolder, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_03.text, 0)
            Case "03_Quality"
                rs.Open defTblMetaDataQuality, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_03.text, 0)
            
            ' 05_contact
            Case "05_ContactType"
                rs.Open defTblMetaDataContactType, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_05.text, 0)
            Case "05_OriginPlace"
                rs.Open defTblMetaDataOriginPlace, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_05.text, 0)
            Case "05_OriginTime"
                rs.Open defTblMetaDataOriginTime, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_05.text, 0)
            Case "05_Rights"
                rs.Open defTblMetaDataRights, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_05.text, 0)
            Case "05_PermissionInternal"
                rs.Open defTblMetaDataPermissionInternal, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_05.text, 0)
            Case "05_PermissionExternal"
                rs.Open defTblMetaDataPermissionExternal, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
                rs.AddNew
                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_05.text, 0)
        End Select
    End With
    
    rs.update
    recordID = rs("ID")
    
    rs.close
    Set rs = Nothing
    
    AddNewMetaDataForeignData = recordID
    
ErrorExiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "AddNewMetaDataForeignData: " & Err.Number & "  " & Err.Description & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
    Resume ErrorExiting
End Function

Public Function checkThisNewTextData(ByVal selCaption As String, ByVal intext As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim errString As String
    Dim resultText As String
    
    resultText = Trim$(intext)
    If Len(resultText) > 0 Then
        checkThisNewTextData = True
    Else
        MsgBox selCaption & vbNewLine & vbNewLine & sysCaptions_common_warning(5), vbCritical, selCaption
    End If
    
    
ErrorExiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkThisNewTextData: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Function

