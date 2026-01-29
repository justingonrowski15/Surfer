Attribute VB_Name = "modComSecurity"
Option Explicit


'********************************************************************************************************
'*** REGISTRY
'********************************************************************************************************
Private Type FILETIME
    lLowDateTime    As Long
    lHighDateTime   As Long
End Type
 
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long
Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegQueryValueExA Lib "advapi32.dll" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByRef lpData As Long, lpcbData As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpData As String, ByVal cbData As Long) As Long
Private Declare Function RegSetValueExA Lib "advapi32.dll" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByRef lpData As Long, ByVal cbData As Long) As Long
Private Declare Function RegSetValueExB Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByRef lpData As Byte, ByVal cbData As Long) As Long

Private Const ERROR_SUCCESS = 0&
Private Const ERROR_BADDB = 1009&
Private Const ERROR_BADKEY = 1010&
Private Const ERROR_CANTOPEN = 1011&
Private Const ERROR_CANTREAD = 1012&
Private Const ERROR_CANTWRITE = 1013&
Private Const ERROR_OUTOFMEMORY = 14&
Private Const ERROR_INVALID_PARAMETER = 87&
Private Const ERROR_ACCESS_DENIED = 5&
Private Const ERROR_NO_MORE_ITEMS = 259&
Private Const ERROR_MORE_DATA = 234&

Private Const REG_NONE = 0&
Private Const REG_SZ = 1&
Private Const REG_EXPAND_SZ = 2&
Private Const REG_BINARY = 3&
Private Const REG_DWORD = 4&
Private Const REG_DWORD_LITTLE_ENDIAN = 4&
Private Const REG_DWORD_BIG_ENDIAN = 5&
Private Const REG_LINK = 6&
Private Const REG_MULTI_SZ = 7&
Private Const REG_RESOURCE_LIST = 8&
Private Const REG_FULL_RESOURCE_DESCRIPTOR = 9&
Private Const REG_RESOURCE_REQUIREMENTS_LIST = 10&

Private Const KEY_QUERY_VALUE = &H1&
Private Const KEY_SET_VALUE = &H2&
Private Const KEY_CREATE_SUB_KEY = &H4&
Private Const KEY_ENUMERATE_SUB_KEYS = &H8&
Private Const KEY_NOTIFY = &H10&
Private Const KEY_CREATE_LINK = &H20&
Private Const READ_CONTROL = &H20000
Private Const WRITE_DAC = &H40000
Private Const WRITE_OWNER = &H80000
Private Const SYNCHRONIZE = &H100000
Private Const STANDARD_RIGHTS_REQUIRED = &HF0000
Private Const STANDARD_RIGHTS_READ = READ_CONTROL
Private Const STANDARD_RIGHTS_WRITE = READ_CONTROL
Private Const STANDARD_RIGHTS_EXECUTE = READ_CONTROL
Private Const KEY_READ = STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY
Private Const KEY_WRITE = STANDARD_RIGHTS_WRITE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY
Private Const KEY_EXECUTE = KEY_READ

Dim hKey As Long, MainKeyHandle As Long
Dim rtn As Long, lBuffer As Long, sBuffer As String
Dim lBufferSize As Long
Dim lDataSize As Long
Dim ByteArray() As Byte

'This constant determins wether or not to display error messages to the
'user. I have set the default value to False as an error message can and
'does become irritating after a while. Turn this value to true if you want
'to debug your programming code when reading and writing to your system
'registry, as any errors will be displayed in a message box.

Private Const DisplayErrorMsg = False

Public Const defAdminPwd As String = "78877"

'********************************************************************************************************
'*** HARDWARE ID
'********************************************************************************************************

Declare Function GetVolumeInformation Lib _
"kernel32" Alias "GetVolumeInformationA" _
(ByVal lpRootPathName As String, _
ByVal lpVolumeNameBuffer As String, _
ByVal nVolumeNameSize As Long, _
lpVolumeSerialNumber As Long, _
lpMaximumComponentLength As Long, _
lpFileSystemFlags As Long, _
ByVal lpFileSystemNameBuffer As String, _
ByVal nFileSystemNameSize As Long) As Long

' variables
Public secOldMode As Boolean
Public allowNewStuffs As Boolean

Private Const webUrlCheck As String = "http://www.42netmedia.com/admin/resources/date/setup.php?"
'Private Const webUrlCheck As String = "http://fortunaradio.hu/42netuser/check.php?"

Public Const regKeyPath As String = "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\SysRun"
Public Const regTitle_Setup = "service"

Public Const regKeyPath_CustomerNR As String = "HKEY_LOCAL_MACHINE\SOFTWARE\42NET\User\NR"
Public Const regTitle_CustomerNR = "nr"

Public lccEndDate As String
Public lccDaysRemain As Integer
Public lccNowTime As String

Public lccNextCheckTime_Web As String
Public lccNextCheckTime_Local As String

Public selSecurityNotifyForm As Form


'Set to True to make the password case-sensitive
#Const CASE_SENSITIVE_PASSWORD = False

Function GetSerialNumber(strDrive As String) As Long
    Dim SerialNum As Long
    Dim Res As Long
    Dim Temp1 As String
    Dim Temp2 As String
    
    On Error GoTo ErrorHandler

    
    Temp1 = String$(255, Chr$(0))
    Temp2 = String$(255, Chr$(0))
    
    'Debug.Print "Temp1: " & Temp1 & " " & Len(Temp1)
    'Debug.Print "Temp2: " & Temp2 & " " & Len(Temp2)
    
    Res = GetVolumeInformation(strDrive, Temp1, Len(Temp1), SerialNum, 0, 0, Temp2, Len(Temp2))
    
    GetSerialNumber = SerialNum

Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetSerialNumber: " & Err.Number)
    Resume Exiting
End Function

Private Function checkFileModifiedDate_Security(ByVal selFile As String) As String
On Error GoTo ErrorHandler

    Dim fso As Scripting.FileSystemObject
    Set fso = New Scripting.FileSystemObject
    Dim filFile As Scripting.file
    Set filFile = fso.GetFile(selFile)
    
    If sFileExist(selFile) = False Then Exit Function
    
    checkFileModifiedDate_Security = FormatDateTime$(filFile.DateLastModified, vbShortDate)
    
    Set fso = Nothing
    Set filFile = Nothing

ErrorExiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkFileModifiedDate_Security: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Function

Public Function ReadingStringFromFile_Security(FileName As String) As String
On Error GoTo ErrorHandler

    Dim variable1 As String
    
    Open FileName For Input As #1
    Input #1, variable1
    
    ReadingStringFromFile_Security = Trim(variable1)
    
    Close #1

ErrorHandler:
    Close #1
End Function

Public Sub WriteStringToFile_Security(selFile As String, selValue As String)
10    On Error GoTo ErrorHandler
        
          Dim file_name As String
          Dim iFile As Integer
       
20        file_name = selFile
          
30        iFile = FreeFile
          
40        If sFileExist(file_name) = True Then
50            removeFileAttr (file_name)
60            Kill (file_name)
70        End If
          
80        Open file_name For Binary As #iFile

90        Put #iFile, , Trim$(selValue)

100       Close #iFile

110   Exit Sub
ErrorHandler:
120       Close #iFile
          Debug.Print file_name
130       Call ErrorLogWrite("ERR", "WriteStringToFile_Security: " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Private Function getHardwareValue() As String
On Error GoTo ErrorHandler
    
    Dim hardwareNR As String
    
    hardwareNR = Trim$(str(GetSerialNumber("C:\")))
    getHardwareValue = XOREncryption(addPrePosts_Setup(hardwareNR), hardwareNR)
    
Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getHardwareValue: " & Err.Description & " " & Erl)
    Resume Exiting
End Function

Private Function getHardwareValueForCheck() As String
On Error GoTo ErrorHandler
    
    Dim hardwareNR As String
    
    hardwareNR = Trim$(str(GetSerialNumber("C:\")))
    getHardwareValueForCheck = hardwareNR
    
Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getHardwareValueForCheck: " & Err.Description & " " & Erl)
    Resume Exiting
End Function


Public Function getStringValueFromRegistry(selKey As String, selName As String, knownLength As Integer) As String
On Error GoTo ErrorHandler
    
    Dim resultString As String
    
    resultString = Left$(GetStringValue(selKey, selName), knownLength)
    
    If Len(resultString) = knownLength Then getStringValueFromRegistry = resultString
    
    
Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getStringValueFromRegistry: " & Err.Description & " " & Erl)
    Resume Exiting
End Function

'********************************************************************************************************
'********************************************************************************************************
'*** new way
'********************************************************************************************************
'********************************************************************************************************
Public Sub goAndCheckNewWay()
On Error GoTo ErrorHandler
    
    If goAndCheck1(False) = False Then
        Call goAndCheck2
    End If
    
Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "goAndCheckNewWay: " & Err.Number)
    Resume Exiting
End Sub

Public Sub CheckSecurityOldMode()
On Error GoTo ErrorHandler
    
    Dim secDrive As String
    Dim secPath As String
    Dim secFile As String
    
    Dim value1 As String
    Dim value2 As String
    
    'MsgBox "still old mode"
    
    
    secOldMode = True
    
    secDrive = "C:\"
    secPath = "_sec\"
    secFile = "security.sec"
    
    If sFileExist(secDrive & secPath & secFile) = True Then
        value1 = Replace$(Trim$(ReadingStringFromFile_Security(secDrive & secPath & secFile)), vbNewLine, "")
        value2 = Replace$(Trim$(getSecurityValueOld(secDrive)), vbNewLine, "")
        
        'MsgBox "1: " & value1 & vbNewLine & "2: " & value2
        'MsgBox value1 = value2
        
        'ErrorLogWrite "", "starts:" & value1 & ":ends len: " & Len(value1)
        'ErrorLogWrite "", "starts:" & value2 & ":ends len: " & Len(value2)
        
        If value1 = value2 Then
            
        Else:
            Call keyError("3")
        End If
    Else
        Call keyError("2")
    End If

Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CheckSecurityOldMode: " & Err.Number)
    Resume Exiting
End Sub

Private Function goAndCheck1(toNotifyAndEnd As Boolean) As Boolean
On Error GoTo ErrorHandler
    
    Dim stringValue As String
    Dim stringForLog As String
    
    stringValue = Trim$(getStringValueFromRegistry(regKeyPath, regTitle_Setup, Len(getHardwareValue))) '   GetStringValue(regKeyPath, regTitle_Setup)
    
    'MsgBox stringValue & vbNewLine & getHardwareValue
    
    'Debug.Print stringValue
    
    Select Case stringValue
        Case getHardwareValue
            stringForLog = Now & " new key found"
            goAndCheck1 = True
        Case Else
            stringForLog = Now & " new key not found"
            ' possible values: "Error", ""
            goAndCheck1 = False
            
            If toNotifyAndEnd = True Then
                keyError "4", "" & Now & " at end new key not found, application terminates"
            End If
    End Select
    
    
Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "goAndCheck1: " & Err.Description & " " & Erl)
    Resume Exiting
End Function

'********************************************************************************************************
'********************************************************************************************************
'*** OLD way
'********************************************************************************************************
'********************************************************************************************************
Public Sub goAndCheck2()
On Error GoTo ErrorHandler
    
    ' security
    Dim secDrive As String
    Dim secPath As String
    Dim secFile As String
    
    Dim secFileFullPath As String
    Dim stringForLog As String
    
    secDrive = "C:\"
    secPath = "_sec\"
    secFile = "security.sec"
    
    secFileFullPath = secDrive & secPath & secFile
    
    stringForLog = Now & " try find old key"
    
    
    If sFileExist(secFileFullPath) = True Then
        'If checkFileModifiedDate_Security(secFileFullPath) < FormatDateTime$(DateSerial(2012, 9, 30), vbShortDate) Then
            If ReadingStringFromFile_Security(secFileFullPath) = getSecurityValueOld(secDrive) Then
                stringForLog = Now & " old key found, move to new"
                
                If secOldMode = False Then
                    CreateKey regKeyPath
                    SetStringValue regKeyPath, regTitle_Setup, getHardwareValue
                End If
            Else:
                stringForLog = Now & " old key (sec file) found, but wrong string value"
                Call keyError("3", stringForLog)
            End If
            
            If secOldMode = False Then
                stringForLog = Now & " remove old key"
                
                If goAndCheck1(True) = True Then
                    removeFileAttr (secFileFullPath)
                    Kill (secFileFullPath)
                End If
            End If
'        Else
'            stringForLog = Now & " old key is created after 2012.09.20"
'            Call keyError("5", stringForLog)
'        End If
    Else
        stringForLog = Now & " neader old key not found"
        Call keyError("2", stringForLog)
    End If
    
    Debug.Print stringForLog

Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CheckSecurity2: " & Err.Number)
    Resume Exiting
End Sub

Private Sub keyError(flag As String, Optional logString As String)
     'Debug.Print logString
     MsgBox "No hardware key! Application will terminate!" & flag, vbCritical    'sysCaptions_common_warning(8)
     End
End Sub

Private Function getSecurityValueOld(selDrive As String) As String
    getSecurityValueOld = secEnCrypt(GetSerialNumber(selDrive))
End Function

Private Function secEnCrypt(text As String) As String
    secEnCrypt = EncryptText(addPrePosts_Setup(text), "11")
End Function

Private Function addPrePosts_Setup(text As String) As String
    addPrePosts_Setup = "42security" & text & "00000000"
End Function

Private Function addPrePosts_Check(text As String) As String
    addPrePosts_Check = "42blablabl" & text & "99999999"
End Function

'********************************************************************************************************
'********************************************************************************************************
'*** OLD encryption
'********************************************************************************************************
'********************************************************************************************************

Public Function EncryptText(strText As String, ByVal strPwd As String) As String
    Dim i As Integer, c As Integer
    Dim strBuff As String
    
    On Error GoTo ErrorHandler


#If Not CASE_SENSITIVE_PASSWORD Then

    'Convert password to upper case
    'if not case-sensitive
    strPwd = UCase$(strPwd)

#End If

    'Encrypt string
    If Len(strPwd) Then
        For i = 1 To Len(strText)
            c = Asc(Mid$(strText, i, 1))
            c = c + Asc(Mid$(strPwd, (i Mod Len(strPwd)) + 1, 1))
            strBuff = strBuff & Chr$(c And &HFF)
        Next i
    Else
        strBuff = strText
    End If
    EncryptText = strBuff

Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "EncryptText: " & Err.Number)
    Resume Exiting
End Function

'Decrypt text encrypted with EncryptText
Public Function DecryptText(strText As String, ByVal strPwd As String) As String
    Dim i As Integer, c As Integer
    Dim strBuff As String
    
    On Error GoTo ErrorHandler


#If Not CASE_SENSITIVE_PASSWORD Then

    'Convert password to upper case
    'if not case-sensitive
    strPwd = UCase$(strPwd)

#End If

    'Decrypt string
    If Len(strPwd) Then
        For i = 1 To Len(strText)
            c = Asc(Mid$(strText, i, 1))
            c = c - Asc(Mid$(strPwd, (i Mod Len(strPwd)) + 1, 1))
            strBuff = strBuff & Chr$(c And &HFF)
        Next i
    Else
        strBuff = strText
    End If
    DecryptText = strBuff
    
Exiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DecryptText: " & Err.Number)
    Resume Exiting
End Function

'********************************************************************************************************
'********************************************************************************************************
'*** XOR
'********************************************************************************************************
'********************************************************************************************************
Public Function XORDecryption(CodeKey As String, dataIn As String) As String
On Error GoTo ErrorHandler
    Dim lonDataPtr As Long
    Dim strDataOut As String
    Dim intXOrValue1 As Integer
    Dim intXOrValue2 As Integer
    

    For lonDataPtr = 1 To (Len(dataIn) / 2)
        'The first value to be XOr-ed comes from the data to be encrypted
        intXOrValue1 = Val("&H" & (Mid$(dataIn, (2 * lonDataPtr) - 1, 2)))
        'The second value comes from the code key
        intXOrValue2 = Asc(Mid$(CodeKey, ((lonDataPtr Mod Len(CodeKey)) + 1), 1))
        
        strDataOut = strDataOut + Chr(intXOrValue1 Xor intXOrValue2)
    Next lonDataPtr
   XORDecryption = strDataOut

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "XORDecryption: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Function XOREncryption(CodeKey As String, dataIn As String) As String
On Error GoTo ErrorHandler
    
    Dim lonDataPtr As Long
    Dim strDataOut As String
    Dim temp As Integer
    Dim tempstring As String
    Dim intXOrValue1 As Integer
    Dim intXOrValue2 As Integer
    

    For lonDataPtr = 1 To Len(dataIn)
        'The first value to be XOr-ed comes from the data to be encrypted
        intXOrValue1 = Asc(Mid$(dataIn, lonDataPtr, 1))
        'The second value comes from the code key
        intXOrValue2 = Asc(Mid$(CodeKey, ((lonDataPtr Mod Len(CodeKey)) + 1), 1))
        
        temp = (intXOrValue1 Xor intXOrValue2)
        tempstring = Hex(temp)
        If Len(tempstring) = 1 Then tempstring = "0" & tempstring
        
        strDataOut = strDataOut + tempstring
    Next lonDataPtr
   XOREncryption = strDataOut

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "XOREncryption: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

'********************************************************************************************************
'*** REGISTRY
'********************************************************************************************************
Private Function SetDWORDValue(SubKey As String, Entry As String, value As Long)

Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_WRITE, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key was open successfully then
      rtn = RegSetValueExA(hKey, Entry, 0, REG_DWORD, value, 4) 'write the value
      If Not rtn = ERROR_SUCCESS Then   'if there was an error writting the value
         If DisplayErrorMsg = True Then 'if the user want errors displayed
            MsgBox ErrorMsg(rtn)        'display the error
         End If
      End If
      rtn = RegCloseKey(hKey) 'close the key
   Else 'if there was an error opening the key
      If DisplayErrorMsg = True Then 'if the user want errors displayed
         MsgBox ErrorMsg(rtn) 'display the error
      End If
   End If
End If

End Function

Private Function GetDWORDValue(SubKey As String, Entry As String)

Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_READ, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key could be opened then
      rtn = RegQueryValueExA(hKey, Entry, 0, REG_DWORD, lBuffer, 4) 'get the value from the registry
      If rtn = ERROR_SUCCESS Then 'if the value could be retreived then
         rtn = RegCloseKey(hKey)  'close the key
         GetDWORDValue = lBuffer  'return the value
      Else                        'otherwise, if the value couldnt be retreived
         GetDWORDValue = "Error"  'return Error to the user
         If DisplayErrorMsg = True Then 'if the user wants errors displayed
            MsgBox ErrorMsg(rtn)        'tell the user what was wrong
         End If
      End If
   Else 'otherwise, if the key couldnt be opened
      GetDWORDValue = "Error"        'return Error to the user
      If DisplayErrorMsg = True Then 'if the user wants errors displayed
         MsgBox ErrorMsg(rtn)        'tell the user what was wrong
      End If
   End If
End If

End Function

Private Function SetBinaryValue(SubKey As String, Entry As String, value As String)
Dim i As Long
Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_WRITE, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key was open successfully then
      lDataSize = Len(value)
      ReDim ByteArray(lDataSize)
      For i = 1 To lDataSize
      ByteArray(i) = Asc(Mid$(value, i, 1))
      Next
      rtn = RegSetValueExB(hKey, Entry, 0, REG_BINARY, ByteArray(1), lDataSize) 'write the value
      If Not rtn = ERROR_SUCCESS Then   'if the was an error writting the value
         If DisplayErrorMsg = True Then 'if the user want errors displayed
            MsgBox ErrorMsg(rtn)        'display the error
         End If
      End If
      rtn = RegCloseKey(hKey) 'close the key
   Else 'if there was an error opening the key
      If DisplayErrorMsg = True Then 'if the user wants errors displayed
         MsgBox ErrorMsg(rtn) 'display the error
      End If
   End If
End If

End Function


Private Function GetBinaryValue(SubKey As String, Entry As String)

Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_READ, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key could be opened
      lBufferSize = 1
      rtn = RegQueryValueEx(hKey, Entry, 0, REG_BINARY, 0, lBufferSize) 'get the value from the registry
      sBuffer = Space(lBufferSize)
      rtn = RegQueryValueEx(hKey, Entry, 0, REG_BINARY, sBuffer, lBufferSize) 'get the value from the registry
      If rtn = ERROR_SUCCESS Then 'if the value could be retreived then
         rtn = RegCloseKey(hKey)  'close the key
         GetBinaryValue = sBuffer 'return the value to the user
      Else                        'otherwise, if the value couldnt be retreived
         GetBinaryValue = "Error" 'return Error to the user
         If DisplayErrorMsg = True Then 'if the user wants to errors displayed
            MsgBox ErrorMsg(rtn)  'display the error to the user
         End If
      End If
   Else 'otherwise, if the key couldnt be opened
      GetBinaryValue = "Error" 'return Error to the user
      If DisplayErrorMsg = True Then 'if the user wants to errors displayed
         MsgBox ErrorMsg(rtn)  'display the error to the user
      End If
   End If
End If

End Function

Private Function DeleteKey(Keyname As String)

Call ParseKey(Keyname, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, Keyname, 0, KEY_WRITE, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key could be opened then
      rtn = RegDeleteKey(hKey, Keyname) 'delete the key
      rtn = RegCloseKey(hKey)  'close the key
   End If
End If

End Function

Private Function GetMainKeyHandle(MainKeyName As String) As Long

Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003
Const HKEY_PERFORMANCE_DATA = &H80000004
Const HKEY_CURRENT_CONFIG = &H80000005
Const HKEY_DYN_DATA = &H80000006
   
Select Case MainKeyName
       Case "HKEY_CLASSES_ROOT"
            GetMainKeyHandle = HKEY_CLASSES_ROOT
       Case "HKEY_CURRENT_USER"
            GetMainKeyHandle = HKEY_CURRENT_USER
       Case "HKEY_LOCAL_MACHINE"
            GetMainKeyHandle = HKEY_LOCAL_MACHINE
       Case "HKEY_USERS"
            GetMainKeyHandle = HKEY_USERS
       Case "HKEY_PERFORMANCE_DATA"
            GetMainKeyHandle = HKEY_PERFORMANCE_DATA
       Case "HKEY_CURRENT_CONFIG"
            GetMainKeyHandle = HKEY_CURRENT_CONFIG
       Case "HKEY_DYN_DATA"
            GetMainKeyHandle = HKEY_DYN_DATA
End Select

End Function

Private Function ErrorMsg(lErrorCode As Long) As String
    
'If an error does accurr, and the user wants error messages displayed, then
'display one of the following error messages

Select Case lErrorCode
       Case 1009, 1015
            ErrorMsg = "The Registry Database is corrupt!"
       Case 2, 1010
            ErrorMsg = "Bad Key Name"
       Case 1011
            ErrorMsg = "Can't Open Key"
       Case 4, 1012
            ErrorMsg = "Can't Read Key"
       Case 5
            ErrorMsg = "Access to this key is denied"
       Case 1013
            ErrorMsg = "Can't Write Key"
       Case 8, 14
            ErrorMsg = "Out of memory"
       Case 87
            ErrorMsg = "Invalid Parameter"
       Case 234
            ErrorMsg = "There is more data than the buffer has been allocated to hold."
       Case Else
            ErrorMsg = "Undefined Error Code:  " & str$(lErrorCode)
End Select

End Function



Public Function GetStringValue(SubKey As String, Entry As String)

Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_READ, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key could be opened then
      sBuffer = Space(255)     'make a buffer
      lBufferSize = Len(sBuffer)
      rtn = RegQueryValueEx(hKey, Entry, 0, REG_SZ, sBuffer, lBufferSize) 'get the value from the registry
      If rtn = ERROR_SUCCESS Then 'if the value could be retreived then
         rtn = RegCloseKey(hKey)  'close the key
         sBuffer = Trim(sBuffer)
         GetStringValue = Left(sBuffer, Len(sBuffer) - 1) 'return the value to the user
      Else                        'otherwise, if the value couldnt be retreived
         GetStringValue = "Error" 'return Error to the user
         If DisplayErrorMsg = True Then 'if the user wants errors displayed then
            MsgBox ErrorMsg(rtn)  'tell the user what was wrong
         
         End If
      End If
   Else 'otherwise, if the key couldnt be opened
      GetStringValue = "Error"       'return Error to the user
      If DisplayErrorMsg = True Then 'if the user wants errors displayed then
         MsgBox ErrorMsg(rtn)        'tell the user what was wrong
      End If
   End If
End If

End Function

Private Sub ParseKey(Keyname As String, Keyhandle As Long)
    
rtn = InStr(Keyname, "\") 'return if "\" is contained in the Keyname

If Left(Keyname, 5) <> "HKEY_" Or Right(Keyname, 1) = "\" Then 'if the is a "\" at the end of the Keyname then
   MsgBox "Incorrect Format:" + Chr(10) + Chr(10) + Keyname 'display error to the user
   Exit Sub 'exit the procedure
ElseIf rtn = 0 Then 'if the Keyname contains no "\"
   Keyhandle = GetMainKeyHandle(Keyname)
   Keyname = "" 'leave Keyname blank
Else 'otherwise, Keyname contains "\"
   Keyhandle = GetMainKeyHandle(Left(Keyname, rtn - 1)) 'seperate the Keyname
   Keyname = Right(Keyname, Len(Keyname) - rtn)
End If

End Sub

Public Function CreateKey(SubKey As String)

Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegCreateKey(MainKeyHandle, SubKey, hKey) 'create the key
   If rtn = ERROR_SUCCESS Then 'if the key was created then
      rtn = RegCloseKey(hKey)  'close the key
   End If
End If

End Function

Public Function SetStringValue(SubKey As String, Entry As String, value As String)

Call ParseKey(SubKey, MainKeyHandle)

If MainKeyHandle Then
   rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_WRITE, hKey) 'open the key
   If rtn = ERROR_SUCCESS Then 'if the key was open successfully then
      rtn = RegSetValueEx(hKey, Entry, 0, REG_SZ, ByVal value, Len(value)) 'write the value
      If Not rtn = ERROR_SUCCESS Then   'if there was an error writting the value
         If DisplayErrorMsg = True Then 'if the user wants errors displayed
            MsgBox ErrorMsg(rtn)        'display the error
         End If
      End If
      rtn = RegCloseKey(hKey) 'close the key
   Else 'if there was an error opening the key
      If DisplayErrorMsg = True Then 'if the user wants errors displayed
         MsgBox ErrorMsg(rtn)        'display the error
      End If
   End If
End If

End Function


'**********************************************************************************************************
'**********************************************************************************************************
'*** http
'**********************************************************************************************************
'**********************************************************************************************************
Public Sub retrieveLccInfo_Web(retrieveAnyway As Boolean)
On Error GoTo ErrorHandler
    
    If retrieveAnyway = False Then Exit Sub
    If secOldMode = True Then Exit Sub
    
    Dim objHTTP As Object
    Set objHTTP = New WinHttp.WinHttpRequest
    
    Dim preText As String
    Dim customerNR As String
    Dim hardware As String
    Dim postText As String
    
    Dim queryString As String
    
    Dim responseText As String
    
     
    preText = "0123456789"
    customerNR = Trim$(getStringValueFromRegistry(regKeyPath_CustomerNR, regTitle_CustomerNR, 8))
    hardware = getHardwareValueForCheck
    postText = "0123456789"

    queryString = preText & customerNR & "|" & hardware & "|itt_lesz_valami_1|itt_lesz_valami_2|" & postText
    queryString = XOREncryption("afterphone", queryString)
    
    'Debug.Print "eredeti:"
    'Debug.Print queryString
    
    
    Const HTTPREQUEST_PROXYSETTING_DEFAULT = 0
    Const HTTPREQUEST_PROXYSETTING_PRECONFIG = 0
    Const HTTPREQUEST_PROXYSETTING_DIRECT = 1
    Const HTTPREQUEST_PROXYSETTING_PROXY = 2
    
    'objHTTP.setProxy HTTPREQUEST_PROXYSETTING_PROXY, "http://192.168.50.56:8080" ', "*.microsoft.com"
    objHTTP.setTimeouts 2000, 2000, 2000, 2000  'Resolve, Connect, Send and Receive
    objHTTP.Open "POST", webUrlCheck, False
    objHTTP.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    objHTTP.send "check=" & queryString
    
    
    
    If objHTTP.status <> 200 Then
        ' report error
        debugInfo "Report error Winhttp", ""
        debugInfo "Status", objHTTP.status
    Else
        debugInfo "ResponseText", objHTTP.responseText
        debugInfo "Status", objHTTP.status
        'debugInfo "StatusText", objHTTP.StatusText
        'debugInfo "GetAllResponseHeaders", objHTTP.GetAllResponseHeaders
        'debugInfo "ResponseBody", objHTTP.ResponseBody
        
        debugInfo "received responseText", objHTTP.responseText
        
        responseText = XORDecryption("AbRaCaDaBrA", objHTTP.responseText)
        debugInfo "decrypted responseText", responseText
        'responseText = simulateCheckAnswer
           
        If processResponseText(responseText) = True Then
            ' store licence info
            debugInfo "lccEndDate", "" & lccEndDate
            debugInfo "lccDaysRemain", "" & lccDaysRemain
            debugInfo "lccNowTime", "" & lccNowTime
            
            storeLicenceInfo
        Else
            debugInfo "Report error", "Can't process responsetext"
        End If
    End If
    
    Set objHTTP = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "retrieveLccInfo_Web: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Function processResponseText(selText As String) As Boolean
10    On Error GoTo ErrorHandler
          
          Dim tmpString As String
          Dim strPos As Integer
          
          
          
          ' license end
20        tmpString = selText
30        strPos = InStr(1, tmpString, "#####")
40        If strPos = 0 Then Exit Function
50        tmpString = Mid$(tmpString, strPos)
60        tmpString = Replace$(tmpString, "#####", "")

70        strPos = InStr(1, tmpString, "&&&&&")
80        If strPos = 0 Then Exit Function
90        tmpString = Left$(tmpString, strPos - 1)
100       tmpString = Replace$(tmpString, "&&&&&", "")
          
110       lccEndDate = tmpString
          
          ' days remain
120       tmpString = selText
130       strPos = InStr(1, tmpString, "<<<<<")
140       If strPos = 0 Then Exit Function
150       tmpString = Mid$(tmpString, strPos)
160       tmpString = Replace$(tmpString, "<<<<<", "")
          
170       strPos = InStr(1, tmpString, ">>>>>")
180       If strPos = 0 Then Exit Function
190       tmpString = Left$(tmpString, strPos - 1)
200       tmpString = Replace$(tmpString, ">>>>>", "")
          
210       lccDaysRemain = Val(tmpString)
          
          ' current time
220       tmpString = selText
230       strPos = InStr(1, tmpString, "[[[[[")
240       If strPos = 0 Then Exit Function
250       tmpString = Mid$(tmpString, strPos)
260       tmpString = Replace$(tmpString, "[[[[[", "")
          
270       strPos = InStr(1, tmpString, "]]]]]")
280       If strPos = 0 Then Exit Function
290       tmpString = Left$(tmpString, strPos - 1)
          
300       lccNowTime = tmpString
          
310       processResponseText = True
          
320   Exit Function
ErrorHandler:
330       Call ErrorLogWrite("ERR", "processResponseText: " & Err.Number & "  " & Err.Description & " " & Erl)
340       Resume Next
End Function

'******************************************************************************************
'*** check if retrieved today
'******************************************************************************************
Public Function checkIfLicenceInfoIsNotStoredToday() As Boolean
On Error GoTo ErrorHandler
    
    Dim secFile As String
    
    
    secFile = defCommonDataPath & "\radio_updated.sav"
    
    If checkFileModifiedDate_Security(secFile) = FormatDateTime$(Date, vbShortDate) Then
        checkIfLicenceInfoIsNotStoredToday = False
    Else
        checkIfLicenceInfoIsNotStoredToday = True
    End If
    
    Debug.Print "checkIfLicenceInfoIsNotStoredToday: " & checkIfLicenceInfoIsNotStoredToday

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIfLicenceInfoIsNotStoredToday: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function


'******************************************************************************************
'*** store
'******************************************************************************************
Private Sub storeLicenceInfo()
On Error GoTo ErrorHandler
    
    Dim actualNR As Integer
    Dim fileWhereToStore_NR As String
    Dim fileWhereToStore_Real As String
    
    Dim lastDay As String
    
    fileWhereToStore_NR = defCommonDataPath & "\radio_updated.sav"
    
    actualNR = setWhereToNrValue
    WriteStringToFile_Security fileWhereToStore_NR, str(actualNR)
    
    fileWhereToStore_Real = getLccFileByNr(actualNR)
    debugInfo "WhereToStore", fileWhereToStore_Real
    
    WriteStringToFile_Security fileWhereToStore_Real, XOREncryption(getEncCodeFromStoreNR(actualNR), lccEndDate)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "storeLicenceInfo: " & Err.Number & "  " & Err.Description)
End Sub

'******************************************************************************************
'*** retrieve
'******************************************************************************************
Public Function retrieveLccInfo_Local() As String
On Error GoTo ErrorHandler
    
    Dim actualNR As Integer
    Dim fileWhereToStore_NR As String
    Dim fileWhereToStore_Real As String
    
    If secOldMode = True Then Exit Function
    
    fileWhereToStore_NR = defCommonDataPath & "\radio_updated.sav"
    If sFileExist(fileWhereToStore_NR) = False Then Exit Function
    
    actualNR = checkNumeric(ReadingStringFromFile_Security(fileWhereToStore_NR))
    'Debug.Print "retrieveLccInfoFromWeb: " & actualNR
    fileWhereToStore_Real = getLccFileByNr(actualNR)
    
    If sFileExist(fileWhereToStore_Real) = False Then Exit Function
    
    retrieveLccInfo_Local = XORDecryption(getEncCodeFromStoreNR(actualNR), ReadingStringFromFile_Security(fileWhereToStore_Real))
    debugInfo "LccInfo", retrieveLccInfo_Local
    
    ' set it global
    'lccEndDate = "2012-10-08"
    lccEndDate = retrieveLccInfo_Local
    
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "retrieveLccInfo_Local: " & Err.Number & "  " & Err.Description)
End Function

Public Function showLccInfoFormatted(showLabel As Label) As String
10    On Error GoTo ErrorHandler
          
          Dim nowDate As Date
          Dim showString As String
          
          ' reset for any case
20        showLabel.Caption = ""
          
30        nowDate = Format(Now, "yyyy/MM/dd HH:nn:ss")
          
40        If secOldMode = True Then
50            showLabel.Caption = ""
60            Exit Function
70        End If
          
          'showString = DateDifferenceSecurity(nowDate, lccExpirationDate)
80        showLabel.Caption = sysCaptions_common_expression(163) & ": " & FormatDateTime(lccEndDate, vbShortDate)
          
90    Exit Function
ErrorHandler:
100       Call ErrorLogWrite("ERR", "showLccInfoFormatted: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function DateDifferenceSecurity(dtdate1 As Date, Optional dtdate2 As Date) As String
On Error GoTo ErrorHandler

    Dim strYears As String
    Dim strMonths As String
    Dim strDays As String
    Dim strHours As String
    Dim strMinutes As String
    
    strMinutes = DateDiff("n", dtdate1, dtdate2)
  
    strHours = strMinutes \ 60
    strDays = strHours \ 24
    strYears = strDays \ 365
    
    ' get remaining minutes
    strMinutes = strMinutes - (strHours * 60)
    
    ' get the remaining hours
    strHours = strHours - (strDays * 24)
    
    'Get the remaining Days
    strDays = strDays - (strYears * 365)
    
    'Get number of months
    strMonths = strDays \ 30
    
    
    
    If strHours < 0 Or strMinutes < 0 Then
        'sysCaptions_common_expression (163)
        DateDifferenceSecurity = "-" & sysCaptions_common_warning(43)
    Else
        DateDifferenceSecurity = "+" & sysCaptions_common_expression(161) & ": " & GetThisLangText(sysCaptions_common_expression(162), strYears & "|" & strMonths & "|" & strDays & "|" & strHours & "|" & strMinutes)
    End If
    
    'strYears & " Year(s) " & strMonths & " Month(s) " & strDays & " Day(s) " & strHours & " Hours " & strMinutes & " Minutes"


Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DateDifferenceSecurity: " & Err.Number & "  " & Err.Description)
End Function

Public Function checkLicenceDifference(callerIS As String, toNotify As Boolean) As Boolean
On Error GoTo ErrorHandler
    
    'lccEndDate
    Dim todayDate As String
    
    If secOldMode = True Then
        checkLicenceDifference = True
        Exit Function
    End If
    
    If App.LogMode = 0 Then
        checkLicenceDifference = True
        Exit Function
    End If
    
    todayDate = Format$(Date, "yyyy-MM-dd")
    
    'MsgBox ("Time: " & todayDate & " / " & lccEndDate)
    
    If (todayDate > lccEndDate) Then
        checkLicenceDifference = False
        
        If toNotify = True Then
            MsgBox sysCaptions_common_warning(42), vbCritical, defApplicationName
        End If
    Else
        checkLicenceDifference = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkLicenceDifference: " & Err.Number & "  " & Err.Description)
End Function

Private Function getEncCodeFromStoreNR(selNr As Integer) As String
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim resultString As String
    
    For i = 1 To 8
        resultString = resultString & Format(selNr, "00")
    Next i
    
    getEncCodeFromStoreNR = resultString
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getEncCodeFromStoreNR: " & Err.Number & "  " & Err.Description)
End Function

Private Function setWhereToNrValue() As Integer
On Error GoTo ErrorHandler
    
    Dim tmpRes As Integer
    Dim lowValue As Integer
    Dim highValue As Integer
    
    Randomize
    
    lowValue = 1
    highValue = 20
    
    tmpRes = highValue - lowValue + 1
    tmpRes = Int(tmpRes * Rnd)
    tmpRes = tmpRes + lowValue
    
    ' for any case
    If tmpRes < lowValue Then tmpRes = lowValue
    If tmpRes > highValue Then tmpRes = highValue
    
    setWhereToNrValue = tmpRes
    
    'Debug.Print "setWhereToNrValue: " & tmpRes
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setWhereToNrValue: " & Err.Number & "  " & Err.Description)
End Function

Private Function getLccFileByNr(selNr As Integer) As String
On Error GoTo ErrorHandler
    
    Select Case selNr
        Case 1
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 2
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 3
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 4
            getLccFileByNr = defCommonPath & "\42ver\NEWS\NEWS.ver"
        Case 5
            getLccFileByNr = defCommonPath & "\42ver\PLAYER\PLAYER.ver"
        Case 6
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 7
            getLccFileByNr = defCommonPath & "\42ver\COMMERCIALS\COMMERCIALS.ver"
        Case 8
            getLccFileByNr = defCommonPath & "\42ver\SIMPLECLX\SIMPLECLX.ver"
        Case 9
            getLccFileByNr = defCommonPath & "\42ver\EDITOR\EDITOR.ver"
        Case 10
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 11
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 12
            getLccFileByNr = defCommonPath & "\42ver\COMMERCIALS\COMMERCIALS.ver"
        Case 13
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 14
            getLccFileByNr = defCommonPath & "\42ver\EDITOR\EDITOR.ver"
        Case 15
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 16
            getLccFileByNr = defCommonPath & "\42ver\SIMPLECLX\SIMPLECLX.ver"
        Case 17
            getLccFileByNr = defCommonPath & "\42ver\EDITOR\EDITOR.ver"
        Case 18
            getLccFileByNr = defCommonPath & "\42ver\NEWS\NEWS.ver"
        Case 19
            getLccFileByNr = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
        Case 20
            getLccFileByNr = defCommonPath & "\42ver\PLAYER\PLAYER.ver"
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLccFileByNr: " & Err.Number & "  " & Err.Description)
End Function

Private Function simulateCheckAnswer() As String
On Error GoTo ErrorHandler
    
    Dim answerText As String
    'AbRaCaDaBrA
    
    answerText = "" & _
    "~u@ec?`Upr?9WLZ??aw?Y^\QI?;?*`>?b^6?DPET??mCg4<0?J?Gh?{8o??}?M?>i?l^fdN??j`?k3tzHq?1??y5K|B??vnR#####&&&&&`>ZI^O?o?c@7y?`s?g*a2Y;?|wCe??B?nQRr?K0>?U??W\qD?MS?5m?N?1~L?kdlEPi?b{^???h??6j??p?94H?e?G;fy71?k?s?5?LF??<??mN~?h?j{?z?^`??JUoC}?n?BVP>?lA^a?8Wh?F^1Rm>3Hv9?^?Y?N???B?0n`????`r?l??k?C*t7?dyj?f`G?\?o@{???D06b?eZl?M?`Kg??@>i???aG?rC7R1j^?^`?V?AN" & _
    "TRCS?se?{G?sb^?T?iyYP?>?S|Bl?;?M^U^?1I?VuGq??oJ`?A?e???>fm?j?k9Z~?8<?K\3H6}??QDcvRFn`??*?W?r`L?wzd?5E?N{?t?27???EoA{?nZ>u?5y?|lr???R>L;1JHq????z??cOK2?e\tw`^Wsh>?47t<<<<<>>>>>??R?V>?W?FI?wJ\C?K?;1tA|5`?h@?8??YN?f?e???ga?Z??6oq?z?rcG`Bks?E^9jAH?S{pQ??}2?~?<^?lTO?y?uvb?4m`>*?O@??<?8Hp2b*Iw?}1?^Am?sCy?jPvq^{5t?>;ofz\4FN?~Z??å??D??KR??e?r?UGEVahc?i?QS" & _
    "?6M?Ynd?0k|?Lg?^93?`Ti???`?Aa?s??n?\?pQh0*C@KWU>?1t}?7?k?j{J?6vr8???By2?bC?Q^??a?ndz\O?|<?qt?1?H@D?{?9?^?ijRVEU}`ZI?S?w?3>?KT?o??;`7c?mF?0?GW?P?L??k4g??h5Nl?>D?Q??f???`AP0??t4K?>Zc;*?g?~VJu`qw>aH8U?S?E?9{h?Yjb|@?z?^3`?}?i?ykL9Oo?^YTg?`Dj???O???7k?r?I?L?vB6Tqo\?G?d@?yF4CY??^~R?3u2W???Hf{c?V*>?bKgSw?}?z0JZ??[[[[[2012-09-21 19:34:59]]]]]?Td?WI?t?1Mo?" & _
    "???JYA^{}^5?sE?R?*P?w?DGL@n??ykH??Nr`?8?m;a?FO??^\`eZh>?Kv~z?ifl???Ujb|`9SQ4?B"

    simulateCheckAnswer = answerText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "simulateCheckAnswer: " & Err.Number & "  " & Err.Description)
End Function

Public Sub debugInfo(selTitle As String, selText As String)
On Error GoTo ErrorHandler
    
    'ErrorLogWrite "", "****************" & selTitle & "******************"
    'ErrorLogWrite "", selText
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "debugInfo: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub saveCustomerNRIfNotStored()
On Error GoTo ErrorHandler
    
    Dim thisValueInRegistry As String
    Dim thisValueInDatabase As String
    Dim query As String

    Dim missingInRegistry As Boolean
    Dim missingInDatabase As Boolean
    
    If secOldMode = True Then Exit Sub

    ' check local stored
    thisValueInRegistry = Trim$(getStringValueFromRegistry(regKeyPath_CustomerNR, regTitle_CustomerNR, 8))
    If Len(thisValueInRegistry) = 0 Then missingInRegistry = True
    
    debugInfo "thisValueInRegistry", thisValueInRegistry

    ' check in database
    If TableExistsUniversal("structure", defLicenceInfoDatabase) = False Then
        missingInDatabase = True
        query = "CREATE TABLE " & defLicenceInfoDatabase & " (" & _
                convertSQLField(defAdoMode, "ID", "identity", 0, "", "") & ", " & _
                convertSQLField(defAdoMode, defLicenceInfoCustomerNR, "varchar", 20, "", "") & ", " & _
                convertSQLField(defAdoMode, defLicenceInfoCreated, "long", 4, "", "DEFAULT 0") & ", " & _
                convertSQLField(defAdoMode, defLicenceInfoComputerName, "varchar", 100, "", "") & ")"

        executeQuery_SQL "structure", query
    Else
        thisValueInDatabase = getLicenceCustomerID
        If Len(thisValueInDatabase) = 0 Then missingInDatabase = True
    End If
    
    debugInfo "thisValueInDatabase", thisValueInDatabase
    
    If missingInRegistry = False And missingInDatabase = True Then
        debugInfo "saveCustomerNRIfNotStored", "customer info exists in registry"
        executeQuery_SQL "structure", "INSERT INTO " & defLicenceInfoDatabase & " (" & defLicenceInfoCustomerNR & ", " & defLicenceInfoCreated & ", " & defLicenceInfoComputerName & ") VALUES ('" & thisValueInRegistry & "', " & NormalToUnix(Now, "") & ", '" & defComputerName & "')"
    ElseIf missingInRegistry = True And missingInDatabase = False Then
        debugInfo "saveCustomerNRIfNotStored", "customer info exists in database"
        CreateKey regKeyPath_CustomerNR
        SetStringValue regKeyPath_CustomerNR, regTitle_CustomerNR, thisValueInDatabase
    ElseIf missingInRegistry = False And missingInDatabase = False Then
        ' case
        If thisValueInRegistry <> thisValueInDatabase Then
            debugInfo "saveCustomerNRIfNotStored", "now is creating key and value: " & thisValueInDatabase
            CreateKey regKeyPath_CustomerNR
            SetStringValue regKeyPath_CustomerNR, regTitle_CustomerNR, thisValueInDatabase
        End If
    ElseIf missingInRegistry = True And missingInDatabase = True Then
        debugInfo "saveCustomerNRIfNotStored", "no customer info neither in registry or database"
        Exit Sub
    End If
    
    If sFileExist(defCommonDataPath & "\cues.cfg") Then
        secOldMode = True
        Exit Sub
    End If
    
    ' case first app started first time
    Dim fileWhereToStore_NR As String
    fileWhereToStore_NR = defCommonDataPath & "\radio_updated.sav"
    If sFileExist(fileWhereToStore_NR) = False Then retrieveLccInfo_Web True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "saveCustomerNRIfNotStored: " & Err.Number & "  " & Err.Description)
End Sub

Public Function getLicenceCustomerID() As String
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim customerNR As String

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient

    rs.Open "SELECT " & defLicenceInfoCustomerNR & ", MAX(ID) FROM " & defLicenceInfoDatabase & " GROUP BY " & defLicenceInfoCustomerNR, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    customerNR = rs(0)

    rs.close
    Set rs = Nothing

    getLicenceCustomerID = customerNR
'
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLicenceCustomerID: " & Err.Number & "  " & Err.Description & Erl)
    Set rs = Nothing
End Function

'random time generation,
Public Function generateRandomTime() As String
On Error GoTo ErrorHandler

    Dim nowTimeInSecs As Long
    Dim resultTimeInSecs As Long
    
    Dim intHour As Integer
    Dim minutes As Integer
    
    Dim resultTimeInString As String
    
    nowTimeInSecs = TimeToSeconds(time)
    
    Randomize ' Initialize random-number generator.
    intHour = Int((6 * Rnd))
    minutes = Int((59 * Rnd) + 1) ' Generate random value between 1 and 6.
 
    resultTimeInSecs = nowTimeInSecs + (3600 * intHour) + (60 * minutes)
    resultTimeInString = SecondsToTimeSecurity(resultTimeInSecs)
    
    generateRandomTime = resultTimeInString

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "generateRandomTime: " & Err.Number & "  " & Err.Description & Erl)
End Function

Public Function SecondsToTimeSecurity(ByVal dSeconds As Double) As String
    On Error Resume Next
    SecondsToTimeSecurity = Format(DateAdd("s", dSeconds, "00:00:00"), "HH:mm:ss")
End Function

Private Sub notifyPlayer()
On Error GoTo ErrorHandler
    
    'Debug.Print "notifyPlayer arrived"
    Call selSecurityNotifyForm.askQuestionPlayer(sysCaptions_common_warning(42), "")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "notifyPlayer: " & Err.Number & "  " & Err.Description & Erl)
End Sub

Public Sub actOnLicenceTimer(Optional isPlayer As Boolean)
On Error GoTo ErrorHandler
    
    Dim nowFormattedTime As String
    nowFormattedTime = Format(time, "HH:nn:ss")
    
    'frm42Player.lblTrack(1).Caption = lccNextCheckTime_Web & " " & nowFormattedTime
     
    If secOldMode = True Then Exit Sub
    
    ' check web
    If Len(lccNextCheckTime_Web) = 0 Then
       lccNextCheckTime_Web = generateRandomTime
    End If
    
    If nowFormattedTime = lccNextCheckTime_Web Then
        If isPlayer = False Then
            ' if outdated, retrieve anyway
            'If checkLicenceDifference(defApplicationName, False) = False Then
                'retrieveLccInfo_Web True
            'Else
                retrieveLccInfo_Web checkIfLicenceInfoIsNotStoredToday
            'End If
        End If
        
        lccNextCheckTime_Web = generateRandomTime
        
        If isPlayer = True Then
            If checkLicenceDifference(defApplicationName, False) = False Then notifyPlayer
        End If
    End If
    
    ' local
    If Len(lccNextCheckTime_Local) = 0 Then
       lccNextCheckTime_Local = generateRandomTime
    End If
    
    If nowFormattedTime = lccNextCheckTime_Local Then
        retrieveLccInfo_Local
        lccNextCheckTime_Local = generateRandomTime
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "actOnLicenceTimer: " & Err.Number & "  " & Err.Description & Erl)
End Sub
