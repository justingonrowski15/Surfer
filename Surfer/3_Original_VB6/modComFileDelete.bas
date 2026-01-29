Attribute VB_Name = "modComFileDelete"
Option Explicit

Public Function DeleteAllFiles(ByVal FolderSpec As String) As Boolean

'Deletes all files in folder specified
'by parameter FolderSpec.  Does not delete
'subfolders or files within subfolders

'Returns True if sucessful, false otherwise

'Requires a reference the Microsoft Scripting Runtime

'EXAMPLE: DeleteAllFiles "C:\Test"
On Error GoTo ErrorHandler

Dim oFs As New FileSystemObject
Dim oFolder As Folder
Dim oFile As file
Dim selFileCreated As Date

If Right$(FolderSpec, 1) = "\" Then FolderSpec = Left$(FolderSpec, Len(FolderSpec) - 1)

'Debug.Print "DeleteAllFiles arrived"

If oFs.FolderExists(FolderSpec) Then
    Set oFolder = oFs.GetFolder(FolderSpec)
    On Error Resume Next
    
    For Each oFile In oFolder.Files
        
        selFileCreated = oFile.DateCreated
        'Debug.Print selFileCreated
        
        oFile.Delete True
         
        'If selFileCreated < Now - 1 Then oFile.Delete True 'setting force to true
                        'deletes read-only file
    Next
    
    DeleteAllFiles = oFolder.Files.Count = 0
    
End If

ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DeleteAllFiles: " & Err.Number & " " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

