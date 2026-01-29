Attribute VB_Name = "modComUpdateDatabase"
Option Explicit

Public Sub createDatabase2(databaseName As String, dbPassword As String)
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
    Call ErrorLogWrite("ERR", "createDatabase2 " & databaseName & " " & Err.Description)
End Sub


