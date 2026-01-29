Attribute VB_Name = "modComCheckVersion"
Option Explicit

Public Function checkVersion(appName As String, thisVersion As String) As String
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim currentVersion As String
    
    file_name = defCurrentVersionPath & "\" & appName & ".ver"
    
    If sFileExist2(file_name) = True Then
        currentVersion = ReadFileContentsString(file_name)
    End If
    
    If currentVersion > thisVersion Then
        checkVersion = currentVersion
    ElseIf currentVersion < thisVersion Then
        Call WriteNewVersion(appName, thisVersion)
    Else
        checkVersion = ""
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkVersion: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Function

Public Sub WriteNewVersion(appName As String, thisVersion As String)
    On Error GoTo ErrorHandler
  
    Dim file_name As String
    Dim iFile As Integer
    
    Dim appVersionPath As String
    Dim useComputername As String
    
    appVersionPath = defCurrentVersionPath
    
    If DirExists(appVersionPath) = False Then
        If CreateDir(appVersionPath) = False Then
            
            Exit Sub
        End If
    End If
    
    file_name = appVersionPath & "\" & appName & ".ver"
    
    
    iFile = FreeFile
    
    If sFileExist2(file_name) = True Then
        removeFileAttr (file_name)
        Kill (file_name)
    End If
    
    Open file_name For Binary As #iFile

    Put #iFile, , thisVersion

    Close #iFile

Exit Sub
ErrorHandler:
    Close #iFile
    Call ErrorLogWrite("ERR", "WriteNewVersion: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub WriteVersion(appName As String, thisVersion As String)
    On Error GoTo ErrorHandler
  
    Dim file_name As String
    Dim iFile As Integer
    
    Dim appVersionPath As String
    Dim useComputername As String
    
    appVersionPath = defCurrentVersionPath & appName
    
    If DirExists(appVersionPath) = False Then
        If CreateDir(appVersionPath) = False Then
            
            Exit Sub
        End If
    End If
    
    useComputername = Replace$(thisComputerName, "[", "")
    useComputername = Replace$(useComputername, "]", "")
    useComputername = Trim(useComputername)
    file_name = appVersionPath & "\" & useComputername & ".ver"
    
    
    iFile = FreeFile
    
    If sFileExist2(file_name) = True Then
        removeFileAttr (file_name)
        Kill (file_name)
    End If
    
    Open file_name For Binary As #iFile

    Put #iFile, , thisVersion

    Close #iFile

Exit Sub
ErrorHandler:
    Close #iFile
    Call ErrorLogWrite("ERR", "WriteVersion: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Function ReadFileContentsString(FileName As String) As String
10    On Error GoTo ErrorHandler
          
          Dim file_name As String
          Dim lFileLen As Long
          Dim iFile As Integer
          Dim fileString As String
                  
20        file_name = FileName
          
30        If sFileExist2(file_name) = False Then
40            ReadFileContentsString = ""
50            Call ErrorLogWrite("ERR", "ReadFileContentsString: " & FileName & " nem található")
60            Exit Function
70        End If
          
80        iFile = FreeFile
90        Open file_name For Binary Access Read As #iFile
100       lFileLen = LOF(iFile)
          
110       fileString = String(lFileLen, " ")
          
120       Get #iFile, , fileString
130       Close #iFile
          
140       ReadFileContentsString = fileString
          
150   Exit Function
ErrorHandler:
160       Close #iFile
170       Call ErrorLogWrite("ERR", "ReadFileContentsString: " & Err.Number & " " & Err.Description & " " & Erl)
End Function

