Attribute VB_Name = "modCommon_Internationalisation_Download"
Option Explicit

Public languagesOnNetListArray() As String
Public Const defLanguagesDirOnWeb As String = "http://www.42netmedia.com/admin/resources/languages/"

Public downLoadActionIs As String
Public isDownLoading As Boolean
Public downLoadingIdleTime As Integer
Public languageIndex As Integer
Public downLoadedLanguages As Integer
Public abortDownload As Boolean

'************************************************************************************************************
'*** OPEN LIST
'************************************************************************************************************
Public Function openLanguagesListFile(logTxt As textbox) As Boolean
On Error GoTo ErrorHandler
    
    Dim FileName As String
    Dim thisLine As String
    Dim newIndex As Long
    Dim items As Integer
    
    
    Erase languagesOnNetListArray
    
    FileName = defCommonPath & "/resources/languages/languages.txt"
    
    Open FileName For Input As #1
    
    Do While Not EOF(1)
        DoEvents
        Line Input #1, thisLine
        
        thisLine = Trim$(thisLine)
        'Debug.Print thisLine
        If InStr(1, thisLine, "lang_") > 0 Then
            If (Not languagesOnNetListArray) = True Then
                newIndex = 0
            Else
                newIndex = UBound(languagesOnNetListArray) + 1
            End If
            
            ReDim Preserve languagesOnNetListArray(newIndex)
            languagesOnNetListArray(newIndex) = thisLine
            
            items = items + 1
        End If
    Loop 'Wend
       
    Close #1
    
    If items > 0 Then
        openLanguagesListFile = True
        XmlWriteLog logTxt, GetThisLangText(sysCaptions_admintools_languages(2), "" & items) ' & " nyelv fájl található"
    Else
        XmlWriteLog logTxt, sysCaptions_admintools_languages(3)
    End If
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Close #1
    Call ErrorLogWrite("ERR", "openLanguagesListFile: " & " " & Err.Description)
    Resume ExitFromSub
End Function

Public Function getExtractLanguagePackNameFromFile(selFile As String) As String
On Error GoTo ErrorHandler
    
    Dim strResult As String
    
    strResult = LCase(selFile)
    strResult = Replace$(strResult, "lang_", "")
    strResult = Replace$(strResult, ".xml", "")
    
    getExtractLanguagePackNameFromFile = UCase(sysCaptions_admintools_languages(15)) & "-" & UCase(strResult)
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Close #1
    Call ErrorLogWrite("ERR", "getExtractLanguagePackNameFromFile: " & " " & Err.Description)
    Resume ExitFromSub
End Function

Public Sub XmlWriteLog(txtBoxIs As textbox, writeString As String)
On Error GoTo ErrorHandler
  
    Dim file_name As String
    Dim fnum As Long
    Dim ErrorS As String
    
    
    With txtBoxIs
        .text = .text & Format(Now, "yyyy.mm.dd HH:mm:ss") & vbTab & writeString & vbNewLine
        .selStart = Len(.text)
    End With
    
    'fnum = FreeFile
    'file_name = defErrorLogPath & "editortracker-" & Format(Date, "yymmdd") & ".new"
    
    'ErrorS = writeString
    
    'Open file_name For Append As fnum
    'Print #fnum, ErrorS
    
    'Close fnum

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "XmlWriteLog: " & " " & Err.Description & " " & Erl)
    'Close fnum
End Sub


Public Function getInetState(selState As Integer) As String
On Error GoTo ErrorHandler

    Select Case selState
        'icHostResolvingHost
        Case 1
            getInetState = "The control is looking up the IP address of the specified host computer."
        
        'icHostResolved
        Case 2
            getInetState = "The control successfully found the IP address of the specified host computer."
        
        'icConnecting
        Case 3
            getInetState = "Csatlakozás a szerverhez..."
            'getInetState = "The control is connecting to the host computer."
        
        'icConnected
        Case 4
            getInetState = "Sikeres csatlakozás"
            'getInetState = "The control successfully connected to the host computer."
        
        'icRequesting
        Case 5
            getInetState = "The control is sending a request to the host computer."
        
        'icRequestSent
        Case 6
            getInetState = "The control successfully sent the request."
        
        'icReceivingResponse
        Case 7
            getInetState = "The control is receiving a response from the host computer."
        
        'icResponseReceived
        Case 8
            getInetState = "The control successfully received a response from the host computer."
        
        'icDisconnecting
        Case 9
            getInetState = "The control is disconnecting from the host computer."
        
        'icDisconnected
        Case 10
            getInetState = "The control successfully disconnected from the host computer."
        
        'icError
        Case 11
            getInetState = "An error occurred in communicating with the host computer."
        
        'icResponseCompleted
        Case 12
            getInetState = "The request has been completed and all data has been received."
    
    End Select
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "openLanguagesListFile: " & " " & Err.Description)
    Resume ExitFromSub
End Function
