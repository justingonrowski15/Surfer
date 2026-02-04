Attribute VB_Name = "modComOnAirChange"
Option Explicit

Public playOutArray() As String
Public playOutPortArray() As Integer

Public Sub fillPlayOutCBO(cbo As ComboBox, selectedPlayOut As Integer)
On Error GoTo ErrorHandler
    
    Dim I As Long
    Dim selComputer As String
    
    With cbo
        .Clear
        .AddItem "Nincs váltás": .ItemData(0) = 0
        
        If (Not playOutArray) = True Then
            .Enabled = False
        Else
            For I = 1 To UBound(playOutArray)
                selComputer = getAvailableElementString(playOutArray, I)
                If Len(selComputer) > 0 Then
                    .AddItem "" & I & ". " & selComputer: .ItemData(.newIndex) = I
                End If
            Next I
        End If
        
        .Enabled = True
        Call SelectItemData(cbo, selectedPlayOut)
    End With
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillPlayOutCBO: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub
