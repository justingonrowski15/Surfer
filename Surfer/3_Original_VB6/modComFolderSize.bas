Attribute VB_Name = "modComFolderSize"
Option Explicit

Public Function GetFolderSize(ByVal strFolder As String) As Long
    Dim fso As FileSystemObject
    
    Set fso = New FileSystemObject
   
    GetFolderSize = fso.GetFolder(strFolder).Size
    Set fso = Nothing
End Function

Public Function GetFolderSizeDouble(ByVal strFolder As String) As Double
    Dim fso As FileSystemObject
    
    Set fso = New FileSystemObject
   
    GetFolderSizeDouble = fso.GetFolder(strFolder).Size / 100
    Set fso = Nothing
End Function



