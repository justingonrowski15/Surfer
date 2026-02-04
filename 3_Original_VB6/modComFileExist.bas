Attribute VB_Name = "modComFileExist"
Option Explicit

Public Function sFileExist(FileName As String) As Boolean
On Error GoTo ErrorHandler
    
    If Len(Dir$(FileName)) > 0 Then
        If FileLen(FileName) = 0 Then
            sFileExist = False
            Exit Function
        Else
            sFileExist = True
        End If
    Else
        sFileExist = False
    End If

ErrorExit:
    Exit Function
ErrorHandler:
    sFileExist = False
    Resume ErrorExit
End Function

Public Function sFileExist2(ByVal FileName As String) As Boolean
On Error GoTo ErrorHandler
    
    If Len(Dir$(FileName)) > 0 Then
        If FileLen(FileName) = 0 Then
            sFileExist2 = False
            Exit Function
        Else
            sFileExist2 = True
        End If
    Else
        sFileExist2 = False
    End If

ErrorExit:
    Exit Function
ErrorHandler:
    sFileExist2 = False
    Resume ErrorExit
End Function
