Attribute VB_Name = "modComCreateDir"
Option Explicit

Public Declare Function MakeSureDirectoryPathExists _
    Lib "imagehlp.dll" (ByVal lpPath As String) As Long

