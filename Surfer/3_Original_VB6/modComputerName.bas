Attribute VB_Name = "modComputerName"
Option Explicit

Private Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Public Function thisComputerName()
On Error Resume Next
    Dim computer_name As String
    Dim length As Long

    computer_name = Space$(256)
    length = Len(computer_name)
    GetComputerName computer_name, length
    computer_name = Left$(computer_name, length)

    thisComputerName = "[" & computer_name & "]"
End Function

Public Function thisComputerName_Normal_LowCase()
On Error Resume Next
    Dim computer_name As String
    Dim length As Long

    computer_name = Space$(256)
    length = Len(computer_name)
    GetComputerName computer_name, length
    computer_name = Left$(computer_name, length)

    thisComputerName_Normal_LowCase = LCase(computer_name)
End Function

