VERSION 5.00
Begin VB.Form frmComDeleteUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H0000FF00&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   285
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   270
   Icon            =   "frmComDeleteUpdate.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   285
   ScaleWidth      =   270
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrUnload 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   4320
      Top             =   960
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   495
      Left            =   4320
      TabIndex        =   1
      Top             =   360
      Width           =   1815
   End
   Begin VB.FileListBox flbUpdate 
      Height          =   2235
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   3855
   End
End
Attribute VB_Name = "frmComDeleteUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub deleteOlderRecords()
On Error GoTo ErrorHandler
    
    Dim i As Long
    
    Dim selFileString As String
    Dim selfilearray() As String
     
    With flbUpdate
        .Path = defLocalTMPPath
        .Pattern = "record*"
        .Refresh
        
        For i = 0 To .ListCount - 1
            Kill .Path & "\" & .List(i)
        Next i
    End With
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteOlderRecords: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Private Sub deleteOlderUpdates()
On Error GoTo ErrorHandler
    
    Dim i As Long
    
    Dim selFileString As String
    Dim selfilearray() As String
     
    With flbUpdate
        .Path = defCommonDataPath
        .Pattern = "*.cup"
        .Refresh
        
'        For i = 0 To .ListCount - 1
'            selFileString = .List(i)
'            selfilearray = Split(selFileString, "_")
'            If selfilearray(2) < today Then
'                Kill .Path & "\" & .List(i)
'            End If
'        Next i
    End With
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteOlderUpdates: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Private Sub unloadUpdates()
On Error GoTo ErrorHandler
    
    Unload Me
    Set frmComDeleteUpdate = Nothing
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "unloadUpdates: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Private Sub tmrUnload_Timer()
On Error GoTo ErrorHandler
    
    tmrUnload.Enabled = False
    
    unloadUpdates
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrUnload_Timer: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler

    Me.Visible = False
    DoEvents
    
    deleteOlderUpdates
    deleteOlderRecords
    
    tmrUnload.Enabled = True
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "delete update load: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub


