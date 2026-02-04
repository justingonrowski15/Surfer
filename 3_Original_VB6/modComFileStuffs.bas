Attribute VB_Name = "ModComFileStuffs"
Option Explicit
Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryA" (ByVal lpPathName As String, lpSecurityAttributes As SECURITY_ATTRIBUTES) As Long

Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Long
End Type

Public Sub CopyFast(Source As String, Destination As String, ProgressBar As Object)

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
    Dim X As Integer 'used in for...next loop
    Dim Whole As Integer
    Dim Part As Integer

    If sFileExist(Source) = False Then
        Call ErrorLogWrite("CATCH-ERR", "CopyFast: hibás forrásfájl: " & Source & " " & Err.Number)

        Exit Sub
    End If
    
    
    Dim destDir As String
    destDir = ExtractPath(Destination)
    
    Screen.MousePointer = vbHourglass

    If DirExists(destDir) = False Then
        CreateDir (destDir)
        'MsgBox "a célkönyvtár nem létezik"
        'Exit Sub
    End If

    If sFileExist(Destination) = True Then
        Call removeFileAttr(Destination)
        Kill (Destination) 'checks if destination file exists. if it does, delete it
    End If


    Open Source For Binary As #1
    Open Destination For Binary As #2

    Whole = LOF(1) \ 20000 'number of whole 20k chunks
    Part = LOF(1) Mod 20000 'remainder at the end
    buffer = String$(20000, 0) 'buffer
    Pointer = 1 'start at position 1
    ProgressBar.min = 0
    ProgressBar.value = 0
    ProgressBar.max = LOF(1)
    ProgressBar.Visible = True

    For X = 1 To Whole
    DoEvents
        Get #1, Pointer, buffer 'get data
        Put #2, Pointer, buffer 'put it to destination file
        Pointer = Pointer + 20000 'put pointer 20k later
        If Pointer < ProgressBar.max Then
            ProgressBar.value = Pointer
        Else
            ProgressBar.value = ProgressBar.max 'update progressbar, make sure it doesn't overflow
        End If
    Next X

    buffer = String$(Part, 0) 'copy the last bit
    Get #1, Pointer, buffer        'get the remaining bytes at the end
    Put #2, Pointer, buffer       'put them
    'ProgressBar.value = ProgressBar.max
    Close
    ProgressBar.Visible = False

    buffer = "" 'reclaim space
    Screen.MousePointer = vbDefault


ExitFromSub:
    Close
    Screen.MousePointer = vbDefault

    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CopyFast: " & Err.Number & " " & Err.Description & " " & Source & " -> " & Destination & Erl)
    Resume ExitFromSub
End Sub

Public Sub CopyFastImport(ByVal Source As String, ByVal Destination As String, ProgressBar As Object)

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
    Dim X As Integer 'used in for...next loop
    Dim Whole As Integer
    Dim Part As Integer

    If sFileExist(Source) = False Then
        Call ErrorLogWrite("CATCH-ERR", "CopyFast: hibás forrásfájl: " & Source & " " & Err.Number)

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
    ProgressBar.min = 0
    ProgressBar.value = 0
    ProgressBar.max = LOF(1)
    ProgressBar.Visible = True

    For X = 1 To Whole
    DoEvents
        Get #1, Pointer, buffer 'get data
        Put #2, Pointer, buffer 'put it to destination file
        Pointer = Pointer + 20000 'put pointer 20k later
        If Pointer < ProgressBar.max Then
            ProgressBar.value = Pointer
        Else
            ProgressBar.value = ProgressBar.max 'update progressbar, make sure it doesn't overflow
        End If
    Next X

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

Public Sub CopyFast_SimpleCLX(caller As String, ByVal Source As String, ByVal Destination As String, ProgressBar As Object)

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
          Dim X As Integer 'used in for...next loop
          Dim Whole As Integer
          Dim Part As Integer

20        If sFileExist2(Source) = False Then
30            Call ErrorLogWrite("CATCH-ERR", "CopyFast_SimpleCLX: hibás forrásfájl: " & Source)
40            Exit Sub
50        End If
          
          Dim destDir As String
60        destDir = ExtractPath(Destination)

70        If DirExists(destDir) = False Then
80            CreateDir (destDir)
              'MsgBox "a célkönyvtár nem létezik"
              'Exit Sub
90        End If

100       If sFileExist2(Destination) = True Then
110           Call removeFileAttr(Destination)
120           Kill (Destination) 'checks if destination file exists. if it does, delete it
130       End If
          
          'frm42Import.Caption = "FILE COPY"

140       Open Source For Binary As #1
150       Open Destination For Binary As #2

160       Whole = LOF(1) \ 20000 'number of whole 20k chunks
170       Part = LOF(1) Mod 20000 'remainder at the end
180       buffer = String$(20000, 0) 'buffer
190       Pointer = 1 'start at position 1
200       ProgressBar.min = 0
210       ProgressBar.value = 0
220       ProgressBar.max = LOF(1)
230       ProgressBar.Visible = True
          ProgressBar.ZOrder 0

240       For X = 1 To Whole
250       DoEvents
260           Get #1, Pointer, buffer 'get data
270           Put #2, Pointer, buffer 'put it to destination file
280           Pointer = Pointer + 20000 'put pointer 20k later
290           If Pointer < ProgressBar.max Then
300               ProgressBar.value = Pointer
310           Else
320               ProgressBar.value = ProgressBar.max 'update progressbar, make sure it doesn't overflow
330           End If
340       Next X

350       buffer = String$(Part, 0) 'copy the last bit
360       Get #1, Pointer, buffer        'get the remaining bytes at the end
370       Put #2, Pointer, buffer       'put them
          
380       Close
390       ProgressBar.Visible = False

410       buffer = "" 'reclaim space

ExitFromSub:
420       Exit Sub
ErrorHandler:
430       Call ErrorLogWrite("ERR", "CopyFast_SimpleCLX: " & caller & " " & Err.Number & " " & Err.Description & " " & Erl & " " & Source & " -> " & Destination)
440       Resume ExitFromSub
End Sub

Public Function ExtractPath(ByVal FullPath As String) As String
    Dim iPos As Integer
    On Error Resume Next
    ExtractPath = FullPath
    iPos = InStrRev(FullPath, "\")
    If iPos > 0 Then
        ExtractPath = Left$(FullPath, iPos - 1)
    End If
End Function

Public Function ExtractFileName(ByVal FullPath As String) As String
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

Public Function renameFileTo42Format(oldFile As String)
On Error GoTo ErrorHandler
    
    Dim tmpFileName As String
    
    tmpFileName = LCase(oldFile)
    tmpFileName = Replace$(tmpFileName, ".wav", "." & defVoiceExt)
    tmpFileName = Replace$(tmpFileName, ".mp3", "." & defVoiceExt)
    tmpFileName = Replace$(tmpFileName, ".ogg", "." & defVoiceExt)
    tmpFileName = Replace$(tmpFileName, ".wma", "." & defVoiceExt)
    tmpFileName = Replace$(tmpFileName, ".raw", "." & defVoiceExt)
    
    Name oldFile As tmpFileName
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "renameFileTo42Format: " & Err.Number)
End Function
