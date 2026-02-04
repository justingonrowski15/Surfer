Attribute VB_Name = "modComDB_MetaData_NonSurfer"
Option Explicit

Public sSourceSelectedIndex As Integer


Public Sub trackerAction_CreateCommandAndSendToApplication(selCommand As String)
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "trackerAction_CreateCommandAndSendToApplication: " & Err.Description & " " & Erl)
End Sub

Public Sub Refresh_Categories(Index As Integer, toForceRefreshDatabase As Boolean)
On Error GoTo ErrorHandler
    
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Refresh_Categories: " & Err.Description & " " & Erl)
End Sub

Public Sub Refresh_Database(selectedIndex As Integer, toForceRefresh As Boolean)
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Refresh_Database: " & Err.Number & " " & Erl)
End Sub
