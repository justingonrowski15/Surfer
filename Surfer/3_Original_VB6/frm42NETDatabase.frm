VERSION 5.00
Begin VB.Form frm42NETDatabase 
   BackColor       =   &H0000FFFF&
   BorderStyle     =   0  'None
   Caption         =   "SQL server"
   ClientHeight    =   225
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   225
   LinkTopic       =   "Form2"
   ScaleHeight     =   225
   ScaleWidth      =   225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "frm42NETDatabase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WithEvents conSQLMaster As ADODB.Connection
Attribute conSQLMaster.VB_VarHelpID = -1
Public WithEvents conSQLSongs As ADODB.Connection
Attribute conSQLSongs.VB_VarHelpID = -1
Public WithEvents conSQLStructures As ADODB.Connection
Attribute conSQLStructures.VB_VarHelpID = -1
Public WithEvents conSQLCommercials As ADODB.Connection
Attribute conSQLCommercials.VB_VarHelpID = -1
Public WithEvents conSQLNews As ADODB.Connection
Attribute conSQLNews.VB_VarHelpID = -1
Public WithEvents conSQLPlaylist As ADODB.Connection
Attribute conSQLPlaylist.VB_VarHelpID = -1
Public WithEvents conSQLAirLog As ADODB.Connection
Attribute conSQLAirLog.VB_VarHelpID = -1
Public WithEvents conSQLPlayer As ADODB.Connection
Attribute conSQLPlayer.VB_VarHelpID = -1

Public WithEvents conSQLLocal As ADODB.Connection
Attribute conSQLLocal.VB_VarHelpID = -1

'*******************************************************************************************
'*** remote
'*******************************************************************************************
Public WithEvents conSQLMasterRemote As ADODB.Connection
Attribute conSQLMasterRemote.VB_VarHelpID = -1
Public WithEvents conSQLSongsRemote As ADODB.Connection
Attribute conSQLSongsRemote.VB_VarHelpID = -1
Public WithEvents conSQLStructuresRemote As ADODB.Connection
Attribute conSQLStructuresRemote.VB_VarHelpID = -1
Public WithEvents conSQLCommercialsRemote As ADODB.Connection
Attribute conSQLCommercialsRemote.VB_VarHelpID = -1
Public WithEvents conSQLNewsRemote As ADODB.Connection
Attribute conSQLNewsRemote.VB_VarHelpID = -1
Public WithEvents conSQLPlaylistRemote As ADODB.Connection
Attribute conSQLPlaylistRemote.VB_VarHelpID = -1
Public WithEvents conSQLAirLogRemote As ADODB.Connection
Attribute conSQLAirLogRemote.VB_VarHelpID = -1

Public blnConnectionProblem As Boolean

' master
Private Sub conSQLMaster_BeginTransComplete(ByVal TransactionLevel As Long, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    'addLogEventSQL "master: BeginTransComplete"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_BeginTransComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLMaster_CommitTransComplete(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
   ' addLogEventSQL "master: CommitTransComplete"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_CommitTransComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLMaster_ConnectComplete(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    'addLogEventSQL "master: ConnectComplete"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_ConnectComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLMaster_Disconnect(adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    'addLogEventSQL "master: Disconnect"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_Disconnect: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLMaster_ExecuteComplete(ByVal RecordsAffected As Long, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pCommand As ADODB.Command, ByVal pRecordset As ADODB.Recordset, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
'    Dim str As String
'
'    str = "master: ExecuteComplete "
'    If RecordsAffected > -1 Then str = str & " records: " & RecordsAffected
'    If adStatus = adStatusErrorsOccurred Then str = str & " error: " & pError.Description
'
'    addLogEventSQL str
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_ExecuteComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLMaster_InfoMessage(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    'addLogEventSQL "master: InfoMessage"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_InfoMessage: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLMaster_WillConnect(ConnectionString As String, userID As String, Password As String, Options As Long, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    'addLogEventSQL "master: WillConnect"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLMaster_WillConnect: " & Err.Number & "  " & Err.Description)
End Sub

' songs
Private Sub conSQLSongs_BeginTransComplete(ByVal TransactionLevel As Long, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    addLogEventSQL "song: BeginTransComplete"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_BeginTransComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_CommitTransComplete(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    addLogEventSQL "song: CommitTransComplete"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_CommitTransComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_ConnectComplete(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    addLogEventSQL "song: ConnectComplete"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_ConnectComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_Disconnect(adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    addLogEventSQL "song: Disconnect"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_Disconnect: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_ExecuteComplete(ByVal RecordsAffected As Long, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pCommand As ADODB.Command, ByVal pRecordset As ADODB.Recordset, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
'    Dim str As String
'
'    DoEvents
'
'    str = "song: ExecuteComplete "
'    If RecordsAffected > -1 Then str = str & " records: " & RecordsAffected
'    If adStatus = adStatusErrorsOccurred Then str = str & " error: " & pError.Description
'
'    addLogEventSQL str

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_ExecuteComplete: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_InfoMessage(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    addLogEventSQL "song: InfoMessage"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_InfoMessage: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_RollbackTransComplete(ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
    addLogEventSQL "song: RollbackTransComplete"
End Sub

Private Sub conSQLSongs_WillConnect(ConnectionString As String, userID As String, Password As String, Options As Long, adStatus As ADODB.EventStatusEnum, ByVal pConnection As ADODB.Connection)
On Error GoTo ErrorHandler
    
    
    addLogEventSQL "song: WillConnect"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "conSQLSongs_WillConnect: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub conSQLSongs_WillExecute(Source As String, CursorType As ADODB.CursorTypeEnum, LockType As ADODB.LockTypeEnum, Options As Long, adStatus As ADODB.EventStatusEnum, ByVal pCommand As ADODB.Command, ByVal pRecordset As ADODB.Recordset, ByVal pConnection As ADODB.Connection)
    DoEvents
    'addLogEventSQL "song: WillExecute"
End Sub
