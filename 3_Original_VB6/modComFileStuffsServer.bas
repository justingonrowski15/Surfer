Attribute VB_Name = "modComFileStuffsServer"
Option Explicit
Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryA" (ByVal lpPathName As String, lpSecurityAttributes As SECURITY_ATTRIBUTES) As Long

Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Long
End Type

Public Sub CopyFast(Source As String, Destination As String, ProgressBar As Object)

10    On Error GoTo ErrorHandler

      '=========================================================================================
      'This sub copies a file, and displays a progress bar of your choice whilst it is doing it.
      'It is dead useful for saving large files in your program.
      '
      'When calling it, you need to pass to it the source and destination files,
      'and the name of the progressbar, e.g:
      '
      'CopyFast "file1.txt", "file2.txt", FrmMain.ProgressBar1
      '
      'it reads the file in 20k chunks, which is much faster than reading byte
      'by byte and displaying progress.
      'You'll have to do your own errorhandling! e.g. if destination file cannot be accessed.
      '
      'by Andrew Beverley
      'email: andrew.beverley@parthus.com
      '=========================================================================================

          Dim buffer As String 'buffer used for copying
          Dim Pointer As Long 'position of pointer in file
          Dim x As Integer 'used in for...next loop
          Dim Whole As Integer
          Dim Part As Integer
          

20        If sFileExist(Source) = False Then
30            Call ErrorLogWrite("CATCH - ERR", "CopyFast: hibás forrásfájl: " & Source & " " & Err.Number)

40            Exit Sub
50        End If
          
          
          Dim destDir As String
60        destDir = ExtractPath(Destination)
          
70        Screen.MousePointer = vbHourglass

80        If DirExists(destDir) = False Then
90            CreateDir (destDir)
              'MsgBox "a célkönyvtár nem létezik"
              'Exit Sub
100       End If

110       If sFileExist(Destination) = True Then
120           Call removeFileAttr(Destination)
130           Kill (Destination) 'checks if destination file exists. if it does, delete it
140       End If


150       Open Source For Binary As #1
160       Open Destination For Binary As #2

170       Whole = LOF(1) \ 20000 'number of whole 20k chunks
180       Part = LOF(1) Mod 20000 'remainder at the end
190       buffer = String$(20000, 0) 'buffer
200       Pointer = 1 'start at position 1
210       ProgressBar.Min = 0
220       ProgressBar.Value = 0
230       ProgressBar.Max = LOF(1)
240       ProgressBar.Visible = True

250       For x = 1 To Whole
260       DoEvents
270           Get #1, Pointer, buffer 'get data
280           Put #2, Pointer, buffer 'put it to destination file
290           Pointer = Pointer + 20000 'put pointer 20k later
300           If Pointer < ProgressBar.Max Then
310               ProgressBar.Value = Pointer
320           Else
330               ProgressBar.Value = ProgressBar.Max 'update progressbar, make sure it doesn't overflow
340           End If
350       Next x

360       buffer = String$(Part, 0) 'copy the last bit
370       Get #1, Pointer, buffer        'get the remaining bytes at the end
380       Put #2, Pointer, buffer       'put them
          'ProgressBar.value = ProgressBar.max
390       Close
400       ProgressBar.Visible = False

410       buffer = "" 'reclaim space
420       Screen.MousePointer = vbDefault


ExitFromSub:
430       Close
440       Screen.MousePointer = vbDefault

450       Exit Sub
ErrorHandler:
460       Call ErrorLogWrite("ERR", "CopyFast: " & Err.Number & " " & Err.Description & " " & Source & " -> " & Destination & " " & Erl)
470       Resume ExitFromSub
End Sub

Public Sub CopyFastImport(Source As String, Destination As String, ProgressBar As Object)

On Error GoTo ErrorHandler

'=========================================================================================
'This sub copies a file, and displays a progress bar of your choice whilst it is doing it.
'It is dead useful for saving large files in your program.
'
'When calling it, you need to pass to it the source and destination files,
'and the name of the progressbar, e.g:
'
'CopyFast "file1.txt", "file2.txt", FrmMain.ProgressBar1
'
'it reads the file in 20k chunks, which is much faster than reading byte
'by byte and displaying progress.
'You'll have to do your own errorhandling! e.g. if destination file cannot be accessed.
'
'by Andrew Beverley
'email: andrew.beverley@parthus.com
'=========================================================================================

    Dim buffer As String 'buffer used for copying
    Dim Pointer As Long 'position of pointer in file
    Dim x As Integer 'used in for...next loop
    Dim Whole As Integer
    Dim Part As Integer

    If sFileExist(Source) = False Then
        Call ErrorLogWrite("CATCH - ERR", "CopyFast: hibás forrásfájl: " & Source & " " & Err.Number)

        Exit Sub
    End If
    
    Dim destDir As String
    destDir = ExtractPath(Destination)

    If DirExists(destDir) = False Then
        CreateDir (destDir)
        'MsgBox "a célkönyvtár nem létezik"
        'Exit Sub
    End If

    If sFileExist(Destination) = True Then
        Call removeFileAttr(Destination)
        Kill (Destination) 'checks if destination file exists. if it does, delete it
    End If
    
    'frm42Import.Caption = "FILE COPY"


    Open Source For Binary As #1
    Open Destination For Binary As #2

    Whole = LOF(1) \ 20000 'number of whole 20k chunks
    Part = LOF(1) Mod 20000 'remainder at the end
    buffer = String$(20000, 0) 'buffer
    Pointer = 1 'start at position 1
    ProgressBar.Min = 0
    ProgressBar.Value = 0
    ProgressBar.Max = LOF(1)
    ProgressBar.Visible = True

    For x = 1 To Whole
    DoEvents
        Get #1, Pointer, buffer 'get data
        Put #2, Pointer, buffer 'put it to destination file
        Pointer = Pointer + 20000 'put pointer 20k later
        If Pointer < ProgressBar.Max Then
            ProgressBar.Value = Pointer
        Else
            ProgressBar.Value = ProgressBar.Max 'update progressbar, make sure it doesn't overflow
        End If
    Next x

    buffer = String$(Part, 0) 'copy the last bit
    Get #1, Pointer, buffer        'get the remaining bytes at the end
    Put #2, Pointer, buffer       'put them
    'ProgressBar.value = ProgressBar.max
    Close
    ProgressBar.Visible = False

    buffer = "" 'reclaim space

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CopyFastImport: " & Err.Number & Err.Description)
    Resume ExitFromSub
End Sub



Public Function ExtractPath(FullPath As String) As String
    Dim iPos As Integer
    On Error Resume Next
    ExtractPath = FullPath
    iPos = InStrRev(FullPath, "\")
    If iPos > 0 Then
        ExtractPath = Left$(FullPath, iPos - 1)
    End If
End Function

Public Function ExtractFileName(FullPath As String) As String
    Dim iPos As Integer
    On Error Resume Next
    ExtractFileName = FullPath
    iPos = InStrRev(FullPath, "\")
    If iPos > 0 Then
        ExtractFileName = Mid$(FullPath, iPos + 1)
    End If
End Function

Public Function DirExists(ByVal sDirName As String) As Boolean
    Dim sDir As String
    On Error Resume Next
    DirExists = False
    ' this is added by me, solve empty sDirname string, was returned as True!!!
    If Len(sDirName) = 0 Then
        DirExists = False
        Exit Function
    End If
    sDir = Dir$(sDirName, vbDirectory)
    If (Len(sDir) > 0) And (Err = 0) Then
        DirExists = True
    End If
End Function

Public Function CreateDir(ByVal PathName As String) As Boolean
    Dim Security As SECURITY_ATTRIBUTES
    Dim lRet As Long
    
    On Error Resume Next
'Create a directory
    lRet = CreateDirectory(PathName, Security)

'If CreateDirectory returns 0, the function has failed
    CreateDir = IIf(lRet <> 0, True, False)
End Function

Function FileExistOrNot(strFile As String) As Integer
'-1 = Does not exists 0 = Exists with zero bytes 1 = Exists > 0 Bytes
'*********************************************************************************
    Dim lSize As Long

    On Error Resume Next
    '* set lSize to -1
    lSize = -1
    'Get the length of the file
    lSize = FileLen(strFile)
    If lSize = 0 Then
        '* File is zero bytes and exists
        FileExistOrNot = 0
    ElseIf lSize > 0 Then
        '* File Exists
        FileExistOrNot = 1
    Else
        '* Does not exist
        FileExistOrNot = -1
    End If
End Function

Public Function DirectoryExists(ByVal DirectoryName As String, ByVal Path As String, Optional ByVal CreateDirectoryIfNotExist As Boolean = False) As Boolean
    On Error GoTo DirectoryExists_Err
    
    Dim fRet As Boolean
    
    If DirExists(Path & "\" & DirectoryName) Then
    ' Directory already exists
        fRet = True
    Else
    ' Directory Doesn't exist
        If CreateDirectoryIfNotExist Then
            If Right$(Path, 1) <> "\" Then
                Path = Path & "\"
            End If
            fRet = CreateDir(Path & DirectoryName)
        Else
            fRet = False
        End If
    End If
    
    DirectoryExists = fRet
    
ErrorExiting:
    Exit Function
DirectoryExists_Err:
    DirectoryExists = False
    Resume ErrorExiting
End Function
