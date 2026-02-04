Attribute VB_Name = "modComFileOperations"
Option Explicit

Private Type SHFILEOPTSTRUCT
  hWnd As Long
  wFunc As Long
  pFrom As String
  pTo As String
  fFlags As Integer
  fAnyOperationsAborted As Long
  hNameMappings As Long
  lpszProgressTitle As Long
End Type

Private Declare Function SHFileOperation Lib "shell32.dll" _
  Alias "SHFileOperationA" (lpFileOp As SHFILEOPTSTRUCT) As Long
  
Public Const FO_COPY = &H2
Public Const FO_DELETE = &H3
Public Const FO_MOVE = &H1
Public Const FO_RENAME = &H4
Public Const FOF_ALLOWUNDO = &H40
Public Const FOF_SILENT = &H4
Public Const FOF_NOCONFIRMATION = &H10
Public Const FOF_RENAMEONCOLLISION = &H8
Public Const FOF_NOCONFIRMMKDIR = &H200
Public Const FOF_FILESONLY = &H80


Public Const FOF_CREATEPROGRESSDLG As Long = &H0
Public Const FOF_MULTIDESTFILES As Long = &H1
Public Const FOF_CONFIRMMOUSE As Long = &H2
Public Const FOF_WANTMAPPINGHANDLE As Long = &H20
Public Const FOF_SIMPLEPROGRESS As Long = &H100


Public Function CopyFileWindowsWay(ByVal sourceFile As String, ByVal DestinationFile As String) As Boolean
On Error GoTo ErrorHandler
   
    Dim lngReturn As Long
    Dim typFileOperation As SHFILEOPTSTRUCT

    With typFileOperation
        .hWnd = 0
        .wFunc = FO_COPY
        .pFrom = sourceFile & vbNullChar & vbNullChar 'source file
        .pTo = DestinationFile & vbNullChar & vbNullChar 'destination file
        .fFlags = FOF_CREATEPROGRESSDLG Or FOF_ALLOWUNDO
    End With

    lngReturn = SHFileOperation(typFileOperation)

    If lngReturn <> 0 Or typFileOperation.fAnyOperationsAborted Then
        CopyFileWindowsWay = False
        Call ErrorLogWrite("ERR", "CopyFileWindowsWay: source: " & sourceFile & "  target: " & DestinationFile)
        Exit Function
    End If
    
    CopyFileWindowsWay = True
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "CopyFileWindowsWay: " & Err.Number & "  " & Err.Description)
End Function

Public Sub CopyFileWindowsWayNoConfirm(ByVal sourceFile As String, ByVal DestinationFile As String)
On Error GoTo ErrorHandler
   
    Dim lngReturn As Long
    Dim typFileOperation As SHFILEOPTSTRUCT

    With typFileOperation
        .hWnd = 0
        .wFunc = FO_COPY
        .pFrom = sourceFile & vbNullChar & vbNullChar 'source file
        .pTo = DestinationFile & vbNullChar & vbNullChar 'destination file
        .fFlags = FOF_CREATEPROGRESSDLG Or FOF_ALLOWUNDO Or FOF_NOCONFIRMATION
    End With

    lngReturn = SHFileOperation(typFileOperation)

    If lngReturn <> 0 Or typFileOperation.fAnyOperationsAborted Then
        Call ErrorLogWrite("ERR", "CopyFileWindowsWayNoConfirm: source: " & sourceFile & "  target: " & DestinationFile)
        MsgBox (Err.Description)
        Exit Sub
    End If
    'MsgBox DestinationFile & " átmásolva", vbInformation, "42 Tools"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CopyFileWindowsWayNoConfirm: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub CopyFileSilentWindows(sourceFile As String, DestinationFile As String)
On Error GoTo ErrorHandler

    Dim lngReturn As Long
    Dim typFileOperation As SHFILEOPTSTRUCT

    With typFileOperation
        .hWnd = 0
        .wFunc = FO_COPY
        .pFrom = sourceFile & vbNullChar & vbNullChar 'source file
        .pTo = DestinationFile & vbNullChar & vbNullChar 'destination file
        .fFlags = FOF_SILENT Or FOF_ALLOWUNDO Or FOF_NOCONFIRMATION
    End With

    lngReturn = SHFileOperation(typFileOperation)

    If lngReturn <> 0 Or typFileOperation.fAnyOperationsAborted Then Exit Sub

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CopyFileSilentWindows: " & Err.Number & "  " & Err.Description)
End Sub

Public Function DeleteFileToRecycleBin(FileName As String) As Integer
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim fop As SHFILEOPTSTRUCT
    With fop
        .wFunc = FO_DELETE
        .pFrom = FileName
        .fFlags = FOF_ALLOWUNDO Or FOF_NOCONFIRMATION
    End With
   
    i = SHFileOperation(fop)
    
    DeleteFileToRecycleBin = i
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DeleteFileToRecycleBin: " & Err.Number & "  " & Err.Description)
End Function



