Attribute VB_Name = "modFunctionsOwnUpload"
Option Explicit

Public Function ExtractFileName(FullPath As String) As String
    Dim iPos As Integer
    On Error Resume Next
    ExtractFileName = FullPath
    iPos = InStrRev(FullPath, "\")
    If iPos > 0 Then
        ExtractFileName = Mid$(FullPath, iPos + 1)
    End If
End Function
