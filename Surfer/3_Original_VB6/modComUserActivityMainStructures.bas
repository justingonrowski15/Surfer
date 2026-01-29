Attribute VB_Name = "modComUserActivityMainStructures"
Option Explicit

Private Type LASTINPUTINFO
        cbSize As Long
        dwTime As Long
End Type

Private Declare Function GetLastInputInfo Lib "user32" (li As LASTINPUTINFO) As Long
Private Declare Function GetTickCount Lib "KERNEL32" () As Long

Public mvarIdleTime As Long
Public databasesAreClosed As Boolean

' Returns system tick count when last input occurred
Public Function GetInputTick(Optional forceValue As Long) As Long
On Error GoTo ErrorHandler
    
    Static LastInputTick As Long
    
        Dim myLI As LASTINPUTINFO
        
        myLI.cbSize = Len(myLI)
        GetLastInputInfo myLI
        GetInputTick = myLI.dwTime
    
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
        displayCaption.backColor = vbGreen
        'displayCaption.Caption = "ON"
    End If
    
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
            displayCaption.backColor = vbRed
            'displayCaption.Caption = "OFF"
        End If
    Else
        Call checkDatabaseIdle(displayCaption)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIdle: " & Err.Number & "  " & Err.Description)
End Sub


