Attribute VB_Name = "modComDB_MetaData_Database_NonPlayer"
Option Explicit

Public Function checkExistMent_DataCBO(cbo As DataCombo, titleField As String, text As String) As Boolean
On Error GoTo ErrorHandler
    
    cbo.text = text
    
    If cbo.MatchedWithList = True Then
        checkExistMent_DataCBO = True
    Else
        checkExistMent_DataCBO = False
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkExistMent_DataCBO: " & Err.Number & "  " & Err.Description)
    checkExistMent_DataCBO = False
End Function

Public Sub fillDataCombo_Songs(cbo As DataCombo, query As String, caller As String)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    Set rs.ActiveConnection = Nothing
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Set .DataSource = rs
            Set .RowSource = rs
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Songs: " & Err.Number & "  " & Err.Description & " " & caller)
    Set rs = Nothing
    CloseConnection "songs", False
End Sub

Public Sub fillDataCombo_Structure(cbo As DataCombo, query As String, caller As String)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    Set rs.ActiveConnection = Nothing
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Set .DataSource = rs
            Set .RowSource = rs
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Structure: " & Err.Number & "  " & Err.Description & " " & caller)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

Public Sub fillDataCombo_News(cbo As DataCombo, query As String, caller As String)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLnews
    If checkSQLDatabase("news") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLNews, adOpenStatic, adLockReadOnly
    Set rs.ActiveConnection = Nothing
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Set .DataSource = rs
            Set .RowSource = rs
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_News: " & Err.Number & "  " & Err.Description & " " & caller)
    Set rs = Nothing
    CloseConnection "news", False
End Sub

Public Sub fillDataCombo_Structure_OwnerRadio(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    Dim thisRadio As String
  
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 60
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        If radioArray_VIS(0) = True Then
            .AddNew
            ![IDF] = 0
            ![TIF] = sysCaptions_common_browser(30) '"Minden állomáson"
        End If
        
        For i = LBound(radioTitleArray) To UBound(radioTitleArray)
            thisRadio = getAvailableElementString(radioTitleArray, CLng(i))
             
            If i > 0 Then
                If Len(thisRadio) > 0 And getAvailableElementBoolean(radioArray_VIS, CLng(i)) = True Then
                    .AddNew
                    ![IDF] = i
                    ![TIF] = thisRadio
                End If
            End If
        Next i
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Structure_OwnerRadio: " & Err.Number & "  " & Err.Description & " " & Erl)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Structure_OwnerRadioWithoutAll(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Long
          Dim thisRadio As String
        
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 60
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            For i = LBound(radioTitleArray) To UBound(radioTitleArray)
90                thisRadio = getAvailableElementString(radioTitleArray, CLng(i))
                   
100               If i > 0 Then
110                   If Len(thisRadio) > 0 And getAvailableElementBoolean(radioArray_VIS, i) = True Then
120                       .AddNew
130                       ![IDF] = i
140                       ![TIF] = thisRadio
150                   End If
160               End If
170           Next i
              
180           .Update
190       End With
          
200       With cbo
              ' unbind the current sources
210           Set .DataSource = Nothing
220           Set .RowSource = Nothing
              
230           If rsTemp.RecordCount > 0 Then
240               rsTemp.MoveFirst
250               Set .DataSource = rsTemp
260               Set .RowSource = rsTemp
270               .ListField = "TIF"
280               .BoundColumn = "IDF"
290           End If
               
300           .ReFill
310           .Refresh
320       End With
          
330       Set rsTemp = Nothing
          
340   Exit Sub
ErrorHandler:
350       Call ErrorLogWrite("ERR", "fillDataCombo_Structure_OwnerRadioWithoutAll: " & Err.Number & "  " & Err.Description & " " & Erl)
360       Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_CompactingGroups(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    
    'Debug.Print "fillDataCombo_CompactingGroups"
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = sysCaptions_common_expression(18) '"Törlés"
        
        .AddNew
        ![IDF] = 1
        ![TIF] = GetThisLangText(sysCaptions_common_expression(26), "1") '"1. csoport"
        
        .AddNew
        ![IDF] = 2
        ![TIF] = GetThisLangText(sysCaptions_common_expression(26), "2") '2. csoport"
        
        .AddNew
        ![IDF] = 3
        ![TIF] = GetThisLangText(sysCaptions_common_expression(26), "3") '"3. csoport"
        
        .AddNew
        ![IDF] = 4
        ![TIF] = GetThisLangText(sysCaptions_common_expression(26), "4") '"4. csoport"
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
            
            Debug.Print rsTemp.RecordCount
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_CompactingGroups: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Songs_CollabMode(cbo As DataCombo)
On Error GoTo ErrorHandler

    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
  
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 10
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = ""
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "&"
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "and"
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "with"
        
        .AddNew
        ![IDF] = 4
        ![TIF] = "feat."
        
        .AddNew
        ![IDF] = 5
        ![TIF] = "vs."
        
        .AddNew
        ![IDF] = 6
        ![TIF] = "pres."
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Songs_CollabMode: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Genres(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "" & Left$(sysCaptions_common_expression(6), 20) ' nincs adat
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "Blues"
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "Classical"
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "Country"
        
        .AddNew
        ![IDF] = 4
        ![TIF] = "Electro/Dance"
        
        .AddNew
        ![IDF] = 5
        ![TIF] = "Electronica"
        
        .AddNew
        ![IDF] = 6
        ![TIF] = "Jazz"
        
        .AddNew
        ![IDF] = 7
        ![TIF] = "Latin"
        
        .AddNew
        ![IDF] = 8
        ![TIF] = "Metal"
        
        .AddNew
        ![IDF] = 9
        ![TIF] = "Mulatós"
        
        .AddNew
        ![IDF] = 10
        ![TIF] = "Pop"
        
        .AddNew
        ![IDF] = 11
        ![TIF] = "RAndB"
        
        .AddNew
        ![IDF] = 12
        ![TIF] = "Rap"
        
        .AddNew
        ![IDF] = 13
        ![TIF] = "Reggae"
        
        .AddNew
        ![IDF] = 14
        ![TIF] = "Rock"
        
        .AddNew
        ![IDF] = 15
        ![TIF] = "Soul"
        
        .AddNew
        ![IDF] = 16
        ![TIF] = "Soundtrack"
        
        .AddNew
        ![IDF] = 17
        ![TIF] = "World"
        
        .AddNew
        ![IDF] = 18
        ![TIF] = "NMMH - 18"
        
        .AddNew
        ![IDF] = 19
        ![TIF] = "NMMH - 19"
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Genres: " & Err.Number & "  " & Err.Description)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Ages(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = Left$(sysCaptions_common_expression(6), 20) ' nincs adat
        
        .AddNew
        ![IDF] = 1
        ![TIF] = Left$(sysCaptions_common_metadata(152), 20) '"Korhatár nélkül"
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "6"
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "12"
        
        .AddNew
        ![IDF] = 4
        ![TIF] = "16"
        
        .AddNew
        ![IDF] = 5
        ![TIF] = "18"
        
        .AddNew
        ![IDF] = 6
        ![TIF] = Left$(sysCaptions_common_metadata(153), 20) '"Nem közzétehetõ"
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Ages: " & Err.Number & "  " & Err.Description)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_PublicService(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "" & sysCaptions_common_expression(6) ' nincs adat
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "T"
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "H"
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "F"
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_PublicService: " & Err.Number & "  " & Err.Description)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_ProgramType(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "" & Left$(sysCaptions_common_expression(6), 20) ' nincs adat
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "A"
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "B"
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "C"
        
        .AddNew
        ![IDF] = 4
        ![TIF] = "D"
        
        .AddNew
        ![IDF] = 5
        ![TIF] = "E"
        
        .AddNew
        ![IDF] = 6
        ![TIF] = "F"
        
        .AddNew
        ![IDF] = 7
        ![TIF] = "G"
        
        .AddNew
        ![IDF] = 8
        ![TIF] = "H"
        
        .AddNew
        ![IDF] = 9
        ![TIF] = "I"
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_ProgramType: " & Err.Number & "  " & Err.Description)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_ProgramTypeForCLX(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "" & Left$(sysCaptions_common_expression(157), 20) ' Nincs definiálva
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "" & Left$(sysCaptions_common_metadata(30), 20) ' Reklám
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "" & Left$(sysCaptions_common_expression(158), 20) ' Mûsorszám
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "" & Left$(sysCaptions_common_expression(159), 20) ' TCR
        
        .AddNew
        ![IDF] = 4
        ![TIF] = "" & Left$(sysCaptions_common_expression(160), 20) ' Közérdekû-közlemény
        
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_ProgramTypeForCLX: " & Err.Number & "  " & Err.Description)
    Set rsTemp = Nothing
End Sub


Public Sub fillDataCombo_Songs_PerformerRole(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "" & Left$(sysCaptions_common_metadata(0), 20)
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "" & Left$(sysCaptions_common_metadata(1), 20)
        
        .AddNew
        ![IDF] = 2
        ![TIF] = "" & Left$(sysCaptions_common_metadata(2), 20)
        
        .AddNew
        ![IDF] = 3
        ![TIF] = "" & Left$(sysCaptions_common_metadata(3), 20)
        
        .AddNew
        ![IDF] = 4
        ![TIF] = "" & Left$(sysCaptions_common_metadata(4), 20)
        
        .AddNew
        ![IDF] = 5
        ![TIF] = "" & Left$(sysCaptions_common_metadata(5), 20)
        
        .AddNew
        ![IDF] = 6
        ![TIF] = "" & Left$(sysCaptions_common_metadata(6), 20) '"Acapella"
        
        .AddNew
        ![IDF] = 7
        ![TIF] = "" & Left$(sysCaptions_common_metadata(7), 20) '"Vegyeskar"
        
        .AddNew
        ![IDF] = 8
        ![TIF] = "" & Left$(sysCaptions_common_metadata(8), 20) '"Zongora"
    
        

        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Songs_PerformerRole: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Songs_HighCat(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 20
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = "" & Left$(sysCaptions_common_metadata(132), 20) '"Nincs kiemelve"
              
110           .AddNew
120           ![IDF] = 1
130           ![TIF] = "" & Left$(sysCaptions_common_metadata(133), 20) '"Kiemelt 1"
              
140           .AddNew
150           ![IDF] = 2
160           ![TIF] = "" & Left$(sysCaptions_common_metadata(134), 20) '"Kiemelt 2"
              
170           .AddNew
180           ![IDF] = 3
190           ![TIF] = "" & Left$(sysCaptions_common_metadata(135), 20) '"Kiemelt 3"
              
              
              
200           .Update
210       End With
          
220       With cbo
              ' unbind the current sources
230           Set .DataSource = Nothing
240           Set .RowSource = Nothing
              
250           If rsTemp.RecordCount > 0 Then
260               rsTemp.MoveFirst
270               Set .DataSource = rsTemp
280               Set .RowSource = rsTemp
290               .ListField = "TIF"
300               .BoundColumn = "IDF"
310           End If
               
320           .ReFill
330           .Refresh
340       End With
          
350       Set rsTemp = Nothing

360   Exit Sub
ErrorHandler:
370       Call ErrorLogWrite("ERR", "fillDataCombo_Songs_HighCat: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
380       Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Songs_StartingMode(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 20
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = "" & Left$(sysCaptions_common_expression(6), 20)
              
110           .AddNew
120           ![IDF] = 1
130           ![TIF] = "" & Left$(sysCaptions_common_metadata(136), 20) '"Indul"
              
140           .AddNew
150           ![IDF] = 2
160           ![TIF] = "" & Left$(sysCaptions_common_metadata(137), 20) '"Nem indul"
              
170           .AddNew
180           ![IDF] = 3
190           ![TIF] = "" & Left$(sysCaptions_common_metadata(138), 20) '"Beúszik"
          
200           .Update
210       End With
          
220       With cbo
              ' unbind the current sources
230           Set .DataSource = Nothing
240           Set .RowSource = Nothing
              
250           If rsTemp.RecordCount > 0 Then
260               rsTemp.MoveFirst
270               Set .DataSource = rsTemp
280               Set .RowSource = rsTemp
290               .ListField = "TIF"
300               .BoundColumn = "IDF"
310           End If
               
320           .ReFill
330           .Refresh
340       End With
          
350       Set rsTemp = Nothing

360   Exit Sub
ErrorHandler:
370       Call ErrorLogWrite("ERR", "fillDataCombo_Songs_StartingMode: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
380       Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Songs_endingMode(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 20
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = "" & Left$(sysCaptions_common_expression(6), 20)
              
110           .AddNew
120           ![IDF] = 1
130           ![TIF] = "" & Left$(sysCaptions_common_metadata(139), 20) '"Lezár"
              
140           .AddNew
150           ![IDF] = 2
160           ![TIF] = "" & Left$(sysCaptions_common_metadata(140), 20) '"Úszik"
              
170           .AddNew
180           ![IDF] = 3
190           ![TIF] = "" & Left$(sysCaptions_common_metadata(141), 20) '"Úszva zár"
          
200           .Update
210       End With
          
220       With cbo
              ' unbind the current sources
230           Set .DataSource = Nothing
240           Set .RowSource = Nothing
              
250           If rsTemp.RecordCount > 0 Then
260               rsTemp.MoveFirst
270               Set .DataSource = rsTemp
280               Set .RowSource = rsTemp
290               .ListField = "TIF"
300               .BoundColumn = "IDF"
310           End If
               
320           .ReFill
330           .Refresh
340       End With
          
350       Set rsTemp = Nothing

360   Exit Sub
ErrorHandler:
370       Call ErrorLogWrite("ERR", "fillDataCombo_Songs_endingMode: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
380       Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Songs_Fit(cbo As DataCombo)
10    On Error GoTo ErrorHandler

          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 20
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = "" & Left$(sysCaptions_common_expression(6), 20)
              
110           For i = 1 To 10
120               .AddNew
130               ![IDF] = i
140               ![TIF] = Trim$(str(i))
150           Next i
              
160           .Update
170       End With
          
180       With cbo
              ' unbind the current sources
190           Set .DataSource = Nothing
200           Set .RowSource = Nothing
              
210           If rsTemp.RecordCount > 0 Then
220               rsTemp.MoveFirst
230               Set .DataSource = rsTemp
240               Set .RowSource = rsTemp
250               .ListField = "TIF"
260               .BoundColumn = "IDF"
270           End If
               
280           .ReFill
290           .Refresh
300       End With
          
310       Set rsTemp = Nothing

320   Exit Sub
ErrorHandler:
330       Call ErrorLogWrite("ERR", "fillDataCombo_Songs_Fit: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
340       Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Structure_ClxType(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 20
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = "" & Left$(sysCaptions_common_metadata(142), 20) '"Általános"
              
110           .AddNew
120           ![IDF] = 1
130           ![TIF] = "" & Left$(sysCaptions_common_metadata(143), 20) '"Hírblokk"
              
140           .AddNew
150           ![IDF] = 2
160           ![TIF] = "" & Left$(sysCaptions_common_metadata(144), 20) '"Reklámblokk"
          
170           .Update
180       End With
          
190       With cbo
              ' unbind the current sources
200           Set .DataSource = Nothing
210           Set .RowSource = Nothing
              
220           If rsTemp.RecordCount > 0 Then
230               rsTemp.MoveFirst
240               Set .DataSource = rsTemp
250               Set .RowSource = rsTemp
260               .ListField = "TIF"
270               .BoundColumn = "IDF"
280           End If
               
290           .ReFill
300           .Refresh
310       End With
          
320       Set rsTemp = Nothing

330   Exit Sub

ErrorHandler:
      'A többlépéses mûvelet hibát okozott. akkor van, ha az adVarChar hossza kisebb, mint a beírandó hossza
340       Call ErrorLogWrite("ERR", "fillDataCombo_Structure_ClxType: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
350       Set rsTemp = Nothing
End Sub



Public Sub fillDataCombo_Songs_MaxFreq(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "-"
       
        .AddNew
        ![IDF] = 3600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "1")
        
        .AddNew
        ![IDF] = 7200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "2")
        
        .AddNew
        ![IDF] = 10800
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "3")
        
        .AddNew
        ![IDF] = 14400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "4")
        
        .AddNew
        ![IDF] = 18000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "5")
        
        .AddNew
        ![IDF] = 21600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "6")
        
        .AddNew
        ![IDF] = 25200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "7")
        
        .AddNew
        ![IDF] = 28800
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "8")
        
        .AddNew
        ![IDF] = 32400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "9")
        
        .AddNew
        ![IDF] = 36000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "10")
        
        .AddNew
        ![IDF] = 39600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "11")
        
        .AddNew
        ![IDF] = 43200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "12")
        
        .AddNew
        ![IDF] = 57600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "16")
        
        .AddNew
        ![IDF] = 72000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "20")
        
        .AddNew
        ![IDF] = 86400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "24")
        
        .AddNew
        ![IDF] = 108600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "30")
        
        .AddNew
        ![IDF] = 129600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "36")
        
        .AddNew
        ![IDF] = 172800
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "48")
        
        .AddNew
        ![IDF] = 216000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "60")
        
        .AddNew
        ![IDF] = 259200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "72")
        
        
    
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Songs_MaxFreq: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
End Sub

Public Sub fillDataCombo_Songs_MaxFreqPerformer(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "-"
       
        .AddNew
        ![IDF] = 3600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "1")
        
        .AddNew
        ![IDF] = 7200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "2")
        
        .AddNew
        ![IDF] = 10800
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "3")
        
        .AddNew
        ![IDF] = 14400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "4")
        
        .AddNew
        ![IDF] = 18000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "5")
        
        .AddNew
        ![IDF] = 21600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "6")
        
        .AddNew
        ![IDF] = 25200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "7")
        
        .AddNew
        ![IDF] = 28800
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "8")
        
        .AddNew
        ![IDF] = 32400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "9")
        
        .AddNew
        ![IDF] = 36000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "10")
        
        .AddNew
        ![IDF] = 39600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "11")
        
        .AddNew
        ![IDF] = 43200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "12")
        
        .AddNew
        ![IDF] = 57600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "16")
        
        .AddNew
        ![IDF] = 72000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "20")
        
        .AddNew
        ![IDF] = 86400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "24")
    
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Songs_MaxFreqPerformer: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
End Sub

Public Sub fillDataCombo_Songs_HourDiff(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "-"
       
        .AddNew
        ![IDF] = 3600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "1")
        
        .AddNew
        ![IDF] = 7200
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "2")
        
        .AddNew
        ![IDF] = 10800
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "3")
        
        .AddNew
        ![IDF] = 14400
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "4")
        
        .AddNew
        ![IDF] = 18000
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "5")
        
        .AddNew
        ![IDF] = 21600
        ![TIF] = "" & GetThisLangText(sysCaptions_common_expression(165), "6")
    
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Songs_HourDiff: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
End Sub


Public Sub fillDataCombo_Structure_YesNo(cbo As DataCombo)
On Error GoTo ErrorHandler
    
    ' Creates a disconnected recordset on the fly
    Dim rsTemp As New ADODB.Recordset
    Dim i As Integer
    
    With rsTemp
        .Fields.Append "IDF", adInteger, 1
        .Fields.Append "TIF", adVarChar, 20
        .CursorType = adOpenKeyset
        .LockType = adLockOptimistic
        .Open
        
        .AddNew
        ![IDF] = 0
        ![TIF] = "" & Left$(sysCaptions_common_expression(11), 20) ' nem
        
        .AddNew
        ![IDF] = 1
        ![TIF] = "" & Left$(sysCaptions_common_expression(10), 20) ' igen
    
        .Update
    End With
    
    With cbo
        ' unbind the current sources
        Set .DataSource = Nothing
        Set .RowSource = Nothing
        
        If rsTemp.RecordCount > 0 Then
            rsTemp.MoveFirst
            Set .DataSource = rsTemp
            Set .RowSource = rsTemp
            .ListField = "TIF"
            .BoundColumn = "IDF"
        End If
         
        .ReFill
        .Refresh
    End With
    
    Set rsTemp = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillDataCombo_Structure_YesNo: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
    Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Structure_UserEnabledOrNot(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 30
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = sysCaptions_common_expression(153) '"Tiltott felhasználó"
              
110           .AddNew
120           ![IDF] = 1
130           ![TIF] = sysCaptions_common_expression(154) '"Engedélyezett felhasználó"
          
140           .Update
150       End With
          
160       With cbo
              ' unbind the current sources
170           Set .DataSource = Nothing
180           Set .RowSource = Nothing
              
190           If rsTemp.RecordCount > 0 Then
200               rsTemp.MoveFirst
210               Set .DataSource = rsTemp
220               Set .RowSource = rsTemp
230               .ListField = "TIF"
240               .BoundColumn = "IDF"
250           End If
               
260           .ReFill
270           .Refresh
280       End With
          
290       Set rsTemp = Nothing

300   Exit Sub
ErrorHandler:
310       Call ErrorLogWrite("ERR", "fillDataCombo_Structure_UserEnabledOrNot: " & Err.Number & "  " & Err.Description & " " & Erl & " " & cbo.name)
320       Set rsTemp = Nothing
End Sub

Public Sub fillDataCombo_Structure_Users(cbo As DataCombo)
10    On Error GoTo ErrorHandler
          
          ' Creates a disconnected recordset on the fly
          Dim rsTemp As New ADODB.Recordset
          Dim i As Integer
          Dim thisUser As String
          
          Dim tmpUserArray() As String
        
20        With rsTemp
30            .Fields.Append "IDF", adInteger, 1
40            .Fields.Append "TIF", adVarChar, 80
50            .CursorType = adOpenKeyset
60            .LockType = adLockOptimistic
70            .Open
              
80            .AddNew
90            ![IDF] = 0
100           ![TIF] = Left$(sysCaptions_common_metadata(239), 80) '"Nincs beállítva"
              
110           tmpUserArray = userArray
              
120           For i = LBound(tmpUserArray) To UBound(tmpUserArray)
130               thisUser = getAvailableElementString(tmpUserArray, CLng(i))
140               If i > 0 Then
150                   If Len(thisUser) > 0 Then
160                       .AddNew
170                       ![IDF] = i
180                       ![TIF] = thisUser
190                   End If
200               End If
210           Next i
              
220           .Update
230       End With
          
240       With cbo
              ' unbind the current sources
250           Set .DataSource = Nothing
260           Set .RowSource = Nothing
              
270           If rsTemp.RecordCount > 0 Then
280               rsTemp.MoveFirst
290               Set .DataSource = rsTemp
300               Set .RowSource = rsTemp
310               .ListField = "TIF"
320               .BoundColumn = "IDF"
330           End If
               
340           .ReFill
350           .Refresh
360       End With
          
370       Set rsTemp = Nothing
          
380   Exit Sub
ErrorHandler:
390       Call ErrorLogWrite("ERR", "fillDataCombo_Structure_Users: " & Err.Number & "  " & Err.Description)
400       Set rsTemp = Nothing
End Sub

'"SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
