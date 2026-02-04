Attribute VB_Name = "modComCreateUserReport"
Option Explicit

Public defUploadScriptMain As String
Public defUploadScriptAdmin As String

Public defLogSendMode As Integer

Public firstRadio As String

' CHECK LAN
Const NETWORK_ALIVE_AOL = &H4
Const NETWORK_ALIVE_LAN = &H1
Const NETWORK_ALIVE_WAN = &H2
Private Declare Function IsNetworkAlive Lib "SENSAPI.DLL" (ByRef lpdwFlags As Long) As Long

' CHECK INTERNET
Private Const FLAG_ICC_FORCE_CONNECTION = &H1
Private Declare Function InternetCheckConnection Lib "wininet.dll" Alias "InternetCheckConnectionA" (ByVal lpszUrl As String, ByVal dwFlags As Long, ByVal dwReserved As Long) As Long


Private Sub readIniSendLog()
On Error GoTo ErrorHandler
    
    defLogSendMode = checkNumeric(sReadINI("LS", "Mode", defCommonSettingsPlayer))
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readIniSendLog: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub


Public Sub Definitions_Own_Update()
On Error GoTo ErrorHandler
    
    readIniSendLog
    
    defUploadScriptMain = "http://www.fortunaradio.hu/42versions/upload_files.php"
    defUploadScriptAdmin = "http://www.fortunaradio.hu/42versions/upload_files.php"
   
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Definitions_Own: " & Err.Number & "  " & Err.Description)
End Sub


Public Function NetworkStatus() As String
On Error GoTo ErrorHandler

    Dim Ret As Long
    Dim str As String
    
    If IsNetworkAlive(Ret) = 0 Then
        str = "" 'The local system is not connected to a network!"
    Else
        str = "The local system is connected to a " + IIf(Ret = NETWORK_ALIVE_AOL, "AOL", IIf(Ret = NETWORK_ALIVE_LAN, "LAN", "WAN")) + " network!"
    End If
    
    NetworkStatus = str

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "NetworkStatus: " & Err.Number & "  " & Err.Description)
End Function

Public Function InternetStatus(webStr As String) As Integer
On Error GoTo ErrorHandler

    InternetStatus = InternetCheckConnection(webStr, FLAG_ICC_FORCE_CONNECTION, 0&)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "InternetStatus: " & Err.Number & "  " & Err.Description)
End Function

Public Function getRadiosCommand()
On Error GoTo ErrorHandler
    
    Dim R As Integer
    Dim str As String
    Dim thisRadio As String
    Dim firstRadioFound As Boolean
    
    For R = LBound(radioArray) To UBound(radioArray)
        thisRadio = radioArray(R)
        If Len(thisRadio) > 0 Then
            If firstRadioFound = False Then
                firstRadioFound = True
                firstRadio = thisRadio & " " & getThisRadioHost(R)
            End If
            str = str & "ID=" & R & " " & thisRadio & " "
        End If
    Next R
    
    getRadiosCommand = str
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getRadiosCommand: " & Err.Number & "  " & Err.Description)
End Function

Public Function createUserReportAction(sendAnyway As Integer) As String
On Error GoTo ErrorHandler
    
    Dim network As String
    
    network = NetworkStatus
    If network = "" Then
        createUserReportAction = "The local system is not connected to a network!"
        Exit Function
    End If
   
    If InternetStatus("http://www.fortunaradio.hu/") = 0 Then
        createUserReportAction = "Connection to http://www.microsoft.hu/ failed!"
        Exit Function
    End If
    
    Definitions_Own_Update
     
    Dim userReport_Previous As String
    Dim userReport_Actual As String
    Dim reportFile As String
    
    reportFile = defCommonDataPath & "\versiondata.txt"
    
    If sFileExist(reportFile) = True Then
        userReport_Previous = Trim(ReadingStringFromFile_methode2(reportFile))
    End If
    
    userReport_Actual = Trim(LCase(createUserReport))
    userReport_Actual = encodeTo(userReport_Actual)
    
    If StrComp(Mid$(userReport_Actual, 400), Mid$(userReport_Previous, 400), vbTextCompare) <> 0 Then
        Call WriteStringToFile(reportFile, userReport_Actual)
        DoEvents
        'Exit Sub
        Dim response_upload As String
        
        If defLogSendMode <> 1 Then
            response_upload = UploadXML(defUploadScriptMain, reportFile, "", "", firstRadio)
        Else
            response_upload = UploadXML(defUploadScriptAdmin, reportFile, "", "", firstRadio)
        End If
        
        createUserReportAction = "new versiondata created"
    Else
        createUserReportAction = "data is same"
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createUserReportAction: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function createUserReport() As String
On Error GoTo ErrorHandler
    
    Dim arSubDir() As String
    Dim sSubDir As String
    Dim i As Integer
    
    Dim selApplication As String
    Dim selDir As String
    
    Dim reportString As String
    Dim placeholder As String
    
    reportString = "start" & "_!_"
    reportString = reportString & Now & "_!_"
    reportString = reportString & "free1" & "_!_"
    reportString = reportString & "free2" & "_!_"
    reportString = reportString & "free3" & "_!_"
    reportString = reportString & "free4" & "_!_"
    reportString = reportString & "free5" & "_!_"
    reportString = reportString & currentUser & "_!_"
    reportString = reportString & getRadiosCommand & "_!_"
    
    ' make offset of 400 chars
    For i = 1 To 400
        placeholder = placeholder & "@"
    Next i
    
    reportString = Format(reportString, "!" & placeholder)
    
    ' first get directories from version directories
    sSubDir = GetSubDir(defCommonPath & "42ver\")
    
    If LenB(sSubDir) <> 0 Then
        arSubDir = Split(sSubDir, ";")
        
        For i = 0 To UBound(arSubDir)
            ' don't list last version files
            If Right$(arSubDir(i), 4) <> ".ver" Then
                selApplication = ExtractFileName(arSubDir(i))   ' extracts not file, but folder
                selDir = arSubDir(i)
                reportString = reportString & selApplication & "_|_" & createVersionStringInFolder(selDir) & "|||"
            End If
        Next i
    End If
    
    createUserReport = reportString
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createUserReport: " & Err.Number & "  " & Err.Description)
End Function

Function createVersionStringInFolder(selFolder As String) As String
On Error GoTo ErrorHandler
    
    Dim arSubDir() As String
    Dim sSubDir As String
    Dim i As Integer
    
    Dim selComputer As String
    Dim selFile As String
    
    Dim reportString As String
    
    ' get files from version directories
    sSubDir = GetSubDir(selFolder)
    
    If LenB(sSubDir) <> 0 Then
        arSubDir = Split(sSubDir, ";")
        
        For i = 0 To UBound(arSubDir)
            ' don't list last version files
            If Right$(arSubDir(i), 4) = ".ver" Then
                selFile = arSubDir(i)
                selComputer = Replace$(ExtractFileName(arSubDir(i)), ".ver", "")
                reportString = reportString & selComputer & " " & ReadingStringFromFile_methode2(selFile) & "~"
            End If
        Next i
    End If
    
    createVersionStringInFolder = reportString
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createVersionStringInFolder: " & Err.Number & "  " & Err.Description)
End Function

Function GetSubDir(ByVal sPath As String, Optional ByVal sPattern As Variant) As Variant

Dim sDir As String
Dim sDirLocationForText As String

On Error GoTo Err_Clk

    If Right$(sPath, 1) <> "\" Then sPath = sPath & "\"
    
        If IsMissing(sPattern) Then
            sDir = Dir$(sPath, vbDirectory)
        Else
            sDir = Dir$(sPath & sPattern, vbDirectory)
        End If
        ' -----------------------------------------------------------
        ' Coded by Shasur for http://vbadud.blogspot.com
        ' -----------------------------------------------------------
        
        Do Until LenB(sDir) = 0
        
        ' -----------------------------------------------------
        ' This will be the location for the sub directory
        ' -----------------------------------------------------
        If sDir <> "." And sDir <> ".." Then
            sDirLocationForText = sDirLocationForText & ";" & sPath & sDir
        End If
        sDir = Dir$
        
        Loop
        
        If Left$(sDirLocationForText, 1) = ";" Then sDirLocationForText = Right(sDirLocationForText, Len(sDirLocationForText) - 1)
        GetSubDir = sDirLocationForText
        
Err_Clk:
        If Err <> 0 Then
        Err.Clear
        Resume Next
End If
End Function

Function UploadXML(webUrl As String, strFileNameWithPath As String, selSecureKey As String, selReportIs As String, selRadioname As String, Optional strUserName As String, Optional strPassword As String) As String
10    On Error GoTo ErrorHandler

          Const HTTPREQUEST_SETCREDENTIALS_FOR_SERVER = 0
          Const HTTPREQUEST_SETCREDENTIALS_FOR_PROXY = 1
          
          Dim WinHttpReq As WinHttp.WinHttpRequest
          Dim strBody As String
          Dim strFile As String
          Dim aPostBody() As Byte
          
          Dim bound As String
          Dim boundSeparator As String
          Dim boundFooter As String
          
20        bound = "AaB03x"
30        boundSeparator = "--" & bound & vbCrLf
40        boundFooter = "--" & bound & "--" & vbCrLf
           
50        Set WinHttpReq = New WinHttpRequest
60        WinHttpReq.Open "POST", webUrl, False
70        If strUserName <> "" And strPassword <> "" Then
80            WinHttpReq.SetCredentials strUserName, strPassword, HTTPREQUEST_SETCREDENTIALS_FOR_SERVER
90        End If
           
100       WinHttpReq.setRequestHeader "Content-Type", "multipart/form-data; boundary=" & bound
110       strBody = boundSeparator

120       strBody = strBody & "Content-Disposition: form-data; name=""" & "securekey" & """" & vbCrLf & vbCrLf & selSecureKey
130       strBody = strBody & vbCrLf & boundSeparator

140       strBody = strBody & "Content-Disposition: form-data; name=""" & "reportis" & """" & vbCrLf & vbCrLf & selReportIs
150       strBody = strBody & vbCrLf & boundSeparator
          
160       strBody = strBody & "Content-Disposition: form-data; name=""" & "radioname" & """" & vbCrLf & vbCrLf & selRadioname
170       strBody = strBody & vbCrLf & boundSeparator
          
180       strFile = getFile(strFileNameWithPath)

190       strBody = strBody & "Content-Disposition: form-data; name=""" & "file" & """; filename=""" & strFileNameWithPath & """" & vbCrLf & _
              "Content-Type: text/xml" & vbCrLf & vbCrLf & strFile & vbCrLf

200       strBody = strBody & boundFooter
          
          'convert to byte array
210       aPostBody = StrConv(strBody, vbFromUnicode)

220       WinHttpReq.send aPostBody
          
230       Do Until WinHttpReq.status = 200
              'Debug.Print WinHttpReq.statusText
240           DoEvents
250       Loop
          
          'txtResponse.text = WinHttpReq.responseText & vbNewLine & _
                            WinHttpReq.responseBody
                            
          'Debug.Print "upload file:"
          'Debug.Print "all response headers: " & WinHttpReq.GetAllResponseHeaders
          'frm42Upload.txtHttpRequest.Text = WinHttpReq.GetAllResponseHeaders
          'frm42Upload.txtHttpResponseBody.Text = WinHttpReq.ResponseBody
          
          'frm42Upload.txtResponseText = WinHttpReq.ResponseText
          
260       UploadXML = WinHttpReq.responseText
          
270       Set WinHttpReq = Nothing
          
280   Exit Function
ErrorHandler:
290       Call ErrorLogWrite("ERR", "UploadXML: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Function getFile(strFileName As String) As String
    Dim strFile As String
    Dim nFile
    
    ' Grap the file
    nFile = FreeFile
    Open strFileName For Binary As #nFile
    strFile = String(LOF(nFile), " ")
    Get #nFile, , strFile
    Close #nFile
    
    getFile = strFile
End Function

Public Function encodeTo(dataIn As String) As String
On Error GoTo ErrorHandler
    
    encodeTo = XOREncryption("CCCCCCCCCCCCCCCCCCCCC", dataIn)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "encodeTo: " & Err.Number & "  " & Err.Description)
End Function

Public Function decodeBack(dataIn As String) As String
On Error GoTo ErrorHandler
    
    decodeBack = XORDecryption("CCCCCCCCCCCCCCCCCCCCC", dataIn)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "decodeBack: " & Err.Number & "  " & Err.Description)
End Function
