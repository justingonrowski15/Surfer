Attribute VB_Name = "modComUserActivity"
Option Explicit

Private Type LASTINPUTINFO
        cbSize As Long
        dwTime As Long
End Type

Private Declare Function GetLastInputInfo Lib "USER32" (li As LASTINPUTINFO) As Long
Private Declare Function GetTickCount Lib "Kernel32" () As Long

Public mvarIdleTime As Long
Public databasesAreClosed As Boolean

' Returns system tick count when last input occurred
Private Function GetInputTick() As Long
On Error GoTo ErrorHandler
    Static LastInputTick As Long
    
    Dim myLI As LASTINPUTINFO
    myLI.cbSize = Len(myLI)
    GetLastInputInfo myLI
    GetInputTick = myLI.dwTime
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetInputTick: " & Err.Number & "  " & Err.Description)
End Function


Public Sub checkDatabaseIdle(displayCaption As asxToolButton)
On Error GoTo ErrorHandler
    
    If databasesAreClosed = True Then
        databasesAreClosed = False
        
        checkSQLDatabase "songs"
        checkSQLDatabase "structure"
        checkSQLDatabase "news"
        checkSQLDatabase "playlist"
       
        displayCaption.BackColor = vbGreen
        'displayCaption.Caption = "ON"
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkDatabaseIdle: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub checkIdle(displayCaption As asxToolButton)
On Error GoTo ErrorHandler
    
    If GetTickCount - GetInputTick > mvarIdleTime Then
        If databasesAreClosed = False Then
            databasesAreClosed = True
            
            CloseConnection "songs", False
            CloseConnection "structure", False
            CloseConnection "news", False
            CloseConnection "playlist", False
            
            displayCaption.BackColor = vbRed
            'displayCaption.Caption = "OFF"
        End If
    Else
        Call checkDatabaseIdle(displayCaption)
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIdle: " & Err.Number & "  " & Err.Description)
End Sub
