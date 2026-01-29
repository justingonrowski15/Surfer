Attribute VB_Name = "modComDB_Access"
Option Explicit

Public Sub createDatabase_Access(databaseName As String, dbPassword As String)
On Error GoTo ErrorHandler

    Dim cat As ADOX.Catalog

    ' Delete the database if it already exists.
    On Error Resume Next
    Kill databaseName
    On Error GoTo ErrorHandler

    Set cat = New ADOX.Catalog
    cat.Create "Provider='Microsoft.Jet.OLEDB.4.0';Data Source=" & databaseName & "; Jet OLEDB:Engine Type=4; Jet OLEDB:Database Password=" & dbPassword

    'Clean up
    Set cat = Nothing

Exit Sub
ErrorHandler:
    Set cat = Nothing
    Call ErrorLogWrite("ERR", "createDatabase_Access " & databaseName & " " & Err.Description)
End Sub

Public Function Create_Table2(databaseName As String, dbPassword As String, tableName As String, tableQuery As String) As String
On Error GoTo ErrorHandler

    Dim conn As adodb.Connection


    ' Open a connection.
    Set conn = New adodb.Connection
    conn.ConnectionString = _
        "Provider=Microsoft.Jet.OLEDB.4.0;Data source=" & databaseName & ";" & _
                    "Jet OLEDB:Database Password=" & dbPassword
    conn.Open

    ' Drop the table if it already exists.
    On Error Resume Next
    conn.Execute "DROP TABLE " & tableName
    On Error GoTo ErrorHandler


    ' Create the Employees table.
    conn.Execute tableQuery

    conn.Close

    Create_Table2 = 1
    DoEvents

Exit Function
ErrorHandler:
    Set conn = Nothing
    Call ErrorLogWrite("ERR", tableName & " in " & databaseName & " " & Err.Description & vbNewLine & tableQuery)
    Create_Table2 = Err.Description
    DoEvents
End Function

Public Function checkTableColumn(databaseName As String, dbPassword As String, tableName As String, columnName As String) As Boolean
On Error GoTo ErrorHandler

    Dim statement As String
    Dim conn As adodb.Connection
    Dim rs As adodb.Recordset

    ' Open a connection.
    Set conn = New adodb.Connection
    conn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data source=" & databaseName & ";" & _
                            "Jet OLEDB:Database Password=" & dbPassword
    conn.Open


    ' Use OpenSchema and get the table names.
    ' The final argument in the parameter array
    ' gives the table's name.
    Set rs = conn.OpenSchema(adSchemaColumns, _
        Array(Empty, Empty, tableName))

    Do While Not rs.EOF
        If rs!COLUMN_NAME = columnName Then
            checkTableColumn = True
            Exit Do
        End If
        rs.MoveNext
    Loop

    rs.Close
    conn.Close

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkTableColumn: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Sub TableRenameTableNameUniversal(databaseIS As String, oldTableName As String, newTableName As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    If checkSQLDatabase(databaseIS) = False Then Exit Sub
    
    If defAdoMode = "mssql" Then
        query = "sp_rename " & oldTableName & ", " & newTableName
        executeQuery_SQL databaseIS, query
        
    Else
        RenameAccessTable databaseIS, oldTableName, newTableName
    End If
        

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableRenameTableNameUniversal: " & Err.Number & "  " & Err.Description & " column: " & newTableName & " " & Erl)
    'Set conn = Nothing
End Sub

Private Sub RenameAccessTable(databaseIS As String, oldName As String, newName As String)
On Error GoTo ErrorHandler
    
   'Create object and connect to DB...
  Dim objADOXDatabase
  Set objADOXDatabase = CreateObject("ADOX.Catalog")
    
   With objADOXDatabase
        Select Case databaseIS
            Case "songs"
                .ActiveConnection = frm42NETDatabase.conSQLSongs
            Case "structure"
                .ActiveConnection = frm42NETDatabase.conSQLStructures
            Case "commercials"
                .ActiveConnection = frm42NETDatabase.conSQLCommercials
            Case "news"
                .ActiveConnection = frm42NETDatabase.conSQLNews
            Case "playlist"
                .ActiveConnection = frm42NETDatabase.conSQLPlaylist
            Case "airlog"
                .ActiveConnection = frm42NETDatabase.conSQLAirLog
        End Select
    End With
  
  'Change the name...
  objADOXDatabase.Tables(oldName).Name = newName

  'Clean up...
  Set objADOXDatabase = Nothing
  
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "RenameAccessTable: " & Err.Description & " ln: " & databaseIS & " " & oldName & " " & newName)
End Sub

Public Sub TableDropIndexUniversal(databaseIS As String, ByVal tableName As String, ByVal fieldName As String)
Dim query As String
    
    If checkSQLDatabase(databaseIS) = False Then Exit Sub
    
    If defAdoMode = "mssql" Then
        query = "IF NOT EXISTS (SELECT name FROM sysindexes WHERE name = '" & fieldName & "')" & _
                "DROP INDEX " & tableName & "." & fieldName
        
        executeQuery_SQL databaseIS, query
        
    Else
        query = "DROP INDEX " & fieldName & " ON " & tableName
        executeQuery_SQL databaseIS, query
    End If

Exit Sub
ErrorHandler:
    Resume Next
    'Call ErrorLogWrite("ERR", "TableDropIndexUniversal: " & Err.Description & " ln: " & databaseIS & " " & tableName & " " & fieldName)
End Sub

Public Function TableDropIndexUniversal_Songs(ByVal tableName As String, ByVal fieldName As String) As Boolean
Dim query As String
    
    If checkSQLDatabase("songs") = False Then Exit Function
    
    If defAdoMode = "mssql" Then
        query = "IF NOT EXISTS (SELECT name FROM sysindexes WHERE name = '" & fieldName & "')" & _
                "DROP INDEX " & tableName & "." & fieldName
        
    Else
        query = "DROP INDEX " & fieldName & " ON " & tableName
    End If
    
    frm42NETDatabase.conSQLSongs.Execute query
    
    TableDropIndexUniversal_Songs = True

ExitFromFunction:
    TableDropIndexUniversal_Songs = False
Exit Function
ErrorHandler:
    Resume ExitFromFunction
    'Call ErrorLogWrite("ERR", "TableDropIndexUniversal_Songs: " & Err.Description & " ln: " & databaseIS & " " & tableName & " " & fieldName)
End Function

