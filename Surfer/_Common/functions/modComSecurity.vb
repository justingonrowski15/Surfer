Option Strict Off
Option Explicit On

Imports _42NET.Common.Database.d42StructureTables
Imports Microsoft.Win32

Module modComSecurity

    '********************************************************************************************************
    '*** REGISTRY
    '********************************************************************************************************
    Private Structure FILETIME
        Dim lLowDateTime As Integer
        Dim lHighDateTime As Integer
    End Structure

    Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Integer, ByVal lpSubKey As String, ByVal ulOptions As Integer, ByVal samDesired As Integer, ByRef phkResult As Integer) As Integer
    Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Integer) As Integer
    Private Declare Function RegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal hKey As Integer, ByVal lpSubKey As String, ByRef phkResult As Integer) As Integer
    Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Integer, ByVal lpSubKey As String) As Integer
    Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Integer, ByVal lpValueName As String, ByVal lpReserved As Integer, ByRef lpType As Integer, ByVal lpData As String, ByRef lpcbData As Integer) As Integer
    Private Declare Function RegQueryValueExA Lib "advapi32.dll" (ByVal hKey As Integer, ByVal lpValueName As String, ByVal lpReserved As Integer, ByRef lpType As Integer, ByRef lpData As Integer, ByRef lpcbData As Integer) As Integer
    Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Integer, ByVal lpValueName As String, ByVal Reserved As Integer, ByVal dwType As Integer, ByVal lpData As String, ByVal cbData As Integer) As Integer
    Private Declare Function RegSetValueExA Lib "advapi32.dll" (ByVal hKey As Integer, ByVal lpValueName As String, ByVal Reserved As Integer, ByVal dwType As Integer, ByRef lpData As Integer, ByVal cbData As Integer) As Integer
    Private Declare Function RegSetValueExB Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Integer, ByVal lpValueName As String, ByVal Reserved As Integer, ByVal dwType As Integer, ByRef lpData As Byte, ByVal cbData As Integer) As Integer

    Private Const ERROR_SUCCESS As Short = 0
    Private Const ERROR_BADDB As Short = 1009
    Private Const ERROR_BADKEY As Short = 1010
    Private Const ERROR_CANTOPEN As Short = 1011
    Private Const ERROR_CANTREAD As Short = 1012
    Private Const ERROR_CANTWRITE As Short = 1013
    Private Const ERROR_OUTOFMEMORY As Short = 14
    Private Const ERROR_INVALID_PARAMETER As Short = 87
    Private Const ERROR_ACCESS_DENIED As Short = 5
    Private Const ERROR_NO_MORE_ITEMS As Short = 259
    Private Const ERROR_MORE_DATA As Short = 234

    Private Const REG_NONE As Short = 0
    Private Const REG_SZ As Short = 1
    Private Const REG_EXPAND_SZ As Short = 2
    Private Const REG_BINARY As Short = 3
    Private Const REG_DWORD As Short = 4
    Private Const REG_DWORD_LITTLE_ENDIAN As Short = 4
    Private Const REG_DWORD_BIG_ENDIAN As Short = 5
    Private Const REG_LINK As Short = 6
    Private Const REG_MULTI_SZ As Short = 7
    Private Const REG_RESOURCE_LIST As Short = 8
    Private Const REG_FULL_RESOURCE_DESCRIPTOR As Short = 9
    Private Const REG_RESOURCE_REQUIREMENTS_LIST As Short = 10

    Private Const KEY_QUERY_VALUE As Integer = &H1
    Private Const KEY_SET_VALUE As Integer = &H2
    Private Const KEY_CREATE_SUB_KEY As Integer = &H4
    Private Const KEY_ENUMERATE_SUB_KEYS As Integer = &H8
    Private Const KEY_NOTIFY As Integer = &H10
    Private Const KEY_CREATE_LINK As Integer = &H20
    Private Const READ_CONTROL As Integer = &H20000
    Private Const WRITE_DAC As Integer = &H40000
    Private Const WRITE_OWNER As Integer = &H80000
    Private Const SYNCHRONIZE As Integer = &H100000
    Private Const STANDARD_RIGHTS_REQUIRED As Integer = &HF0000
    Private Const STANDARD_RIGHTS_READ As Integer = READ_CONTROL
    Private Const STANDARD_RIGHTS_WRITE As Integer = READ_CONTROL
    Private Const STANDARD_RIGHTS_EXECUTE As Integer = READ_CONTROL
    Private Const KEY_READ As Boolean = STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY
    Private Const KEY_WRITE As Boolean = STANDARD_RIGHTS_WRITE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY
    Private Const KEY_EXECUTE As Boolean = KEY_READ

    Dim hKey, MainKeyHandle As Integer
    Dim rtn, lBuffer As Integer
    Dim sBuffer As String
    Dim lBufferSize As Integer
    Dim lDataSize As Integer
    Dim ByteArray() As Byte

    '    'This constant determins wether or not to display error messages to the
    '    'user. I have set the default value to False as an error message can and
    '    'does become irritating after a while. Turn this value to true if you want
    '    'to debug your programming code when reading and writing to your system
    '    'registry, as any errors will be displayed in a message box.

    Private Const DisplayErrorMsg As Boolean = False

    '********************************************************************************************************
    '*** HARDWARE ID
    '********************************************************************************************************




    Private Const webUrlCheck As String = "https://www.42net.llc/admin/resources/date/setup.php?"
    ''Private Const webUrlCheck As String = "http://www.42netmedia.com/admin/resources/date/setup.php?"
    '    'Private Const webUrlCheck As String = "http://fortunaradio.hu/42netuser/check.php?"




    '    'Set to True to make the password case-sensitive
#Const CASE_SENSITIVE_PASSWORD = False


    Function GetSerialNumber(ByRef strDrive As String) As Integer
        GetSerialNumber = 0
        Dim intSerialNumber As Integer
        Dim intResult As Integer
        Dim strTemp1 As String
        Dim strTemp2 As String

        Try
            strTemp1 = New String(Chr(0), 255)
            strTemp2 = New String(Chr(0), 255)

            intResult = SafeNativeMethods.GetVolumeInformation(strDrive, strTemp1, strTemp1.Length, intSerialNumber, 0, 0, strTemp2, strTemp2.Length)

            GetSerialNumber = intSerialNumber
        Catch ex As Exception
            clsComLog.ErrorLogWrite("GetSerialNumber", ex.ToString())
        End Try
    End Function

    Private Function checkFileModifiedDate_Security(ByVal selFile As String) As String

        Dim returnString As String

        Try
            If sFileExist2(selFile) = False Then
                Return ""
                Exit Function
            End If

            returnString = FormatDateTime(FileDateTime(selFile), DateFormat.ShortDate)
            Return returnString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkFileModifiedDate_Security: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function ReadingStringFromFile_Security(ByRef FileName As String) As String

        Dim strReturn As String

        strReturn = ""

        Try
            If sFileExist2(FileName) = False Then
                Return ""
                Exit Function
            End If

            FileOpen(1, FileName, OpenMode.Input)
            Microsoft.VisualBasic.FileSystem.Input(1, strReturn)
            strReturn = Trim(strReturn)

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "ReadingStringFromFile_S: " & ex.ToString)
            Return ""
        Finally
            FileClose(1)
        End Try
    End Function

    Public Sub WriteStringToFile_Security(ByVal selFile As String, ByVal selValue As String)

        Dim file_name As String
        Dim iFile As Short

        Try
20:         file_name = selFile

30:         iFile = FreeFile()

40:         If sFileExist2(file_name) = True Then
50:             'removeFileAttr((file_name))
60:             Kill(file_name)
70:         End If

80:         FileOpen(iFile, file_name, OpenMode.Binary)

90:         'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(iFile, Trim(selValue))

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "WriteStringToFile_Security: " & ex.ToString)
        Finally
100:        FileClose(iFile)
        End Try
    End Sub

    Private Function getHardwareValue() As String

        Dim hardwareNR As String
        Dim returnStr As String

        Try
            hardwareNR = Trim(Str(GetSerialNumber("C:\")))
            returnStr = XOREncryption(addPrePosts_Setup(hardwareNR), hardwareNR)
            Return returnStr
        Catch ex As Exception
            Return ""
            Call clsComLog.ErrorLogWrite("ERR", "getHardwareValue: " & ex.ToString)
        End Try
    End Function

    Private Function getHardwareValueForCheck() As String

        Dim hardwareNR As String

        Try
            hardwareNR = Trim(Str(GetSerialNumber("C:\")))
            Return hardwareNR
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getHardwareValueForCheck: " & ex.ToString)
            Return ""
        End Try
    End Function


    Private Function getStringValueFromRegistry(ByRef selKey As String, ByRef selName As String, ByRef knownLength As Short) As String

        Dim resultString As String

        Try
            'UPGRADE_WARNING: Couldn't resolve default property of object GetStringValue(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            resultString = Left(GetStringValue(selKey, selName), knownLength)
            'MessageBox.Show(resultString)
            If Len(resultString) = knownLength Then
                Return resultString
            Else
                Return ""
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getStringValueFromRegistry: " & ex.ToString)
            Return ""
        End Try
    End Function

    '********************************************************************************************************
    '********************************************************************************************************
    '*** new way
    '********************************************************************************************************
    '********************************************************************************************************
    Public Sub goAndCheckNewWay()

        If goAndCheck1(False) = False Then
            Call goAndCheck2()
        End If

    End Sub

    Public Sub CheckSecurityOldMode()

        Dim secFile As String
        Dim secDrive As String

        Dim value1 As String
        Dim value2 As String

        Try
            secOldMode = True
            secFile = "C:\_sec\security.sec"
            secDrive = "C:\"

            If sFileExist2(secFile) = True Then
                value1 = ReadingStringFromFile_Security(secFile)
                value1 = Trim(value1)
                value1 = Replace(value1, vbNewLine, "")

                value2 = getSecurityValueOld(secDrive)
                value2 = Trim(value2)
                value2 = Replace(value2, vbNewLine, "")

                If value1 = value2 Then

                Else
                    Call keyError("3")
                End If
            Else
                Call keyError("2")
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CheckSecurityOldMode: " & ex.ToString)
        End Try
    End Sub

    Private Function goAndCheck1(ByRef toNotifyAndEnd As Boolean) As Boolean

        Dim stringValue As String
        Dim stringForLog As String
        Dim returnValue As Boolean

        stringForLog = ""

        Try
            stringValue = getStringValueFromRegistry(regKeyPath, regTitle_Setup, Len(getHardwareValue)) '   GetStringValue(regKeyPath, regTitle_Setup)

            Select Case stringValue
                Case getHardwareValue()
                    stringForLog = Now & " new key found"
                    returnValue = True
                Case Else
                    stringForLog = Now & " new key not found"
                    ' possible values: "Error", ""
                    returnValue = False

                    If toNotifyAndEnd = True Then
                        keyError("4", "" & Now & " at end new key not found, application terminates")
                    End If
            End Select
            Return returnValue
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "goAndCheck1: " & ex.ToString)
            Return False
        End Try
    End Function

    '********************************************************************************************************
    '********************************************************************************************************
    '*** OLD way
    '********************************************************************************************************
    '********************************************************************************************************
    Public Sub goAndCheck2()

        ' security
        Dim secDrive As String
        Dim secPath As String
        Dim secFile As String

        Dim secFileFullPath As String
        Dim stringForLog As String

        stringForLog = ""

        Try
            secDrive = "C:\"
            secPath = "_sec\"
            secFile = "security.sec"

            secFileFullPath = secDrive & secPath & secFile

            stringForLog = Now & " try find old key"

            If sFileExist2(secFileFullPath) = True Then
                'If checkFileModifiedDate_Security(secFileFullPath) < FormatDateTime$(DateSerial(2012, 9, 30), vbShortDate) Then
                If ReadingStringFromFile_Security(secFileFullPath) = getSecurityValueOld(secDrive) Then
                    stringForLog = Now & " old key found, move to new"

                    If secOldMode = False Then
                        CreateKey(regKeyPath)
                        SetStringValue(regKeyPath, regTitle_Setup, getHardwareValue)
                    End If
                Else
                    stringForLog = Now & " old key (sec file) found, but wrong string value"
                    Call keyError("3", stringForLog)
                End If

                If secOldMode = False Then
                    stringForLog = Now & " remove old key"

                    If goAndCheck1(True) = True Then
                        Kill((secFileFullPath))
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
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CheckSecurity2: " & ex.ToString)
        End Try

    End Sub

    Private Sub keyError(ByRef flag As String, Optional ByRef logString As String = "")
        'Debug.Print logString
        MsgBox("No hardware key! Application will terminate!" & flag, MsgBoxStyle.Critical) 'sysCaptions_common_warning(8)
        'End
    End Sub

    Private Function getSecurityValueOld(ByRef selDrive As String) As String
        getSecurityValueOld = secEnCrypt(CStr(GetSerialNumber(selDrive)))
    End Function

    Private Function secEnCrypt(ByRef text As String) As String
        secEnCrypt = EncryptText(addPrePosts_Setup(text), "11")
    End Function

    Private Function addPrePosts_Setup(ByRef text As String) As String
        addPrePosts_Setup = "42security" & text & "00000000"
    End Function

    Private Function addPrePosts_Check(ByRef text As String) As String
        addPrePosts_Check = "42blablabl" & text & "99999999"
    End Function

    '    '********************************************************************************************************
    '    '********************************************************************************************************
    '    '*** OLD encryption
    '    '********************************************************************************************************
    '    '********************************************************************************************************

    Public Function EncryptText(ByRef strText As String, ByVal strPwd As String) As String
        Dim i, c As Short
        Dim strBuff As String

        Try
            strBuff = ""

#If Not CASE_SENSITIVE_PASSWORD Then

            'Convert password to upper case
            'if not case-sensitive
            strPwd = UCase(strPwd)

#End If

            'Encrypt string
            If Len(strPwd) Then
                For i = 1 To Len(strText)
                    c = Asc(Mid(strText, i, 1))
                    c = c + Asc(Mid(strPwd, (i Mod Len(strPwd)) + 1, 1))
                    strBuff = strBuff & Chr(c And &HFF)
                Next i
            Else
                strBuff = strText
            End If

            Return strBuff

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("COM - ERR", "EncryptText: " & ex.ToString)
            Return ""
        End Try
    End Function

    'Decrypt text encrypted with EncryptText
    Public Function DecryptText(ByRef strText As String, ByVal strPwd As String) As String
        Dim i, c As Short
        Dim strBuff As String

        Try
            strBuff = ""

#If Not CASE_SENSITIVE_PASSWORD Then

            'Convert password to upper case
            'if not case-sensitive
            strPwd = UCase(strPwd)
#End If

            'Decrypt string
            If Len(strPwd) Then
                For i = 1 To Len(strText)
                    c = Asc(Mid(strText, i, 1))
                    c = c - Asc(Mid(strPwd, (i Mod Len(strPwd)) + 1, 1))
                    strBuff = strBuff & Chr(c And &HFF)
                Next i
            Else
                strBuff = strText
            End If

            Return strBuff
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("COM - ERR", "DecryptText: " & ex.ToString)
            Return ""
        End Try
    End Function

    '********************************************************************************************************
    '********************************************************************************************************
    '*** XOR
    '********************************************************************************************************
    '********************************************************************************************************
    Public Function XORDecryption(ByRef CodeKey As String, ByRef dataIn As String) As String

        Dim lonDataPtr As Integer
        Dim strDataOut As String
        Dim intXOrValue1 As Short
        Dim intXOrValue2 As Short

        Try
            strDataOut = ""
            For lonDataPtr = 1 To (Len(dataIn) / 2)
                'The first value to be XOr-ed comes from the data to be encrypted
                intXOrValue1 = Val("&H" & (Mid(dataIn, (2 * lonDataPtr) - 1, 2)))
                'The second value comes from the code key
                intXOrValue2 = Asc(Mid(CodeKey, (lonDataPtr Mod Len(CodeKey)) + 1, 1))

                strDataOut = strDataOut & Chr(intXOrValue1 Xor intXOrValue2)
            Next lonDataPtr

            Return strDataOut

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "XORDecryption: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function XOREncryption(ByRef CodeKey As String, ByRef dataIn As String) As String

        Dim lonDataPtr As Integer
        Dim strDataOut As String
        Dim temp As Short
        Dim tempstring As String
        Dim intXOrValue1 As Short
        Dim intXOrValue2 As Short

        Try
            strDataOut = ""
            For lonDataPtr = 1 To Len(dataIn)
                'The first value to be XOr-ed comes from the data to be encrypted
                intXOrValue1 = Asc(Mid(dataIn, lonDataPtr, 1))
                'The second value comes from the code key
                intXOrValue2 = Asc(Mid(CodeKey, (lonDataPtr Mod Len(CodeKey)) + 1, 1))

                temp = (intXOrValue1 Xor intXOrValue2)
                tempstring = Hex(temp)
                If Len(tempstring) = 1 Then tempstring = "0" & tempstring

                strDataOut = strDataOut & tempstring
            Next lonDataPtr

            Return strDataOut

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "XOREncryption: " & ex.ToString)
            Return ""
        End Try
    End Function

    '********************************************************************************************************
    '*** REGISTRY
    '********************************************************************************************************
    Private Sub SetDWORDValue(ByRef SubKey As String, ByRef Entry As String, ByRef value As Integer)

        Try
            Call ParseKey(SubKey, MainKeyHandle)

            If MainKeyHandle Then
                rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_WRITE, hKey) 'open the key
                If rtn = ERROR_SUCCESS Then 'if the key was open successfully then
                    rtn = RegSetValueExA(hKey, Entry, 0, REG_DWORD, value, 4) 'write the value
                    If Not rtn = ERROR_SUCCESS Then 'if there was an error writting the value
                        If DisplayErrorMsg = True Then 'if the user want errors displayed
                            MsgBox(ErrorMsg(rtn)) 'display the error
                        End If
                    End If
                    rtn = RegCloseKey(hKey) 'close the key
                Else 'if there was an error opening the key
                    If DisplayErrorMsg = True Then 'if the user want errors displayed
                        MsgBox(ErrorMsg(rtn)) 'display the error
                    End If
                End If
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "XOREncryption: " & ex.ToString)
        End Try
    End Sub

    Private Function GetDWORDValue(ByRef SubKey As String, ByRef Entry As String) As Object

        Dim returnString As String

        Try
            Call ParseKey(SubKey, MainKeyHandle)

            returnString = ""
            If MainKeyHandle Then
                rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_READ, hKey) 'open the key
                If rtn = ERROR_SUCCESS Then 'if the key could be opened then
                    rtn = RegQueryValueExA(hKey, Entry, 0, REG_DWORD, lBuffer, 4) 'get the value from the registry
                    If rtn = ERROR_SUCCESS Then 'if the value could be retreived then
                        rtn = RegCloseKey(hKey) 'close the key
                        'UPGRADE_WARNING: Couldn't resolve default property of object GetDWORDValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                        returnString = lBuffer 'return the value
                    Else 'otherwise, if the value couldnt be retreived
                        'UPGRADE_WARNING: Couldn't resolve default property of object GetDWORDValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                        returnString = "Error" 'return Error to the user
                        If DisplayErrorMsg = True Then 'if the user wants errors displayed
                            MsgBox(ErrorMsg(rtn)) 'tell the user what was wrong
                        End If
                    End If
                Else 'otherwise, if the key couldnt be opened
                    'UPGRADE_WARNING: Couldn't resolve default property of object GetDWORDValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'

                    If DisplayErrorMsg = True Then 'if the user wants errors displayed
                        MsgBox(ErrorMsg(rtn)) 'tell the user what was wrong
                    End If
                    returnString = "Error" 'return Error to the user
                End If
            End If

            Return returnString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "XOREncryption: " & ex.ToString)
            Return ""
        End Try

    End Function

    'Private Function SetBinaryValue(ByRef SubKey As String, ByRef Entry As String, ByRef value As String) As Object
    '    Dim i As Integer
    '    Dim returnString As String

    '    Try
    '        Call ParseKey(SubKey, MainKeyHandle)

    '        If MainKeyHandle Then
    '            rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_WRITE, hKey) 'open the key
    '            If rtn = ERROR_SUCCESS Then 'if the key was open successfully then
    '                lDataSize = Len(value)
    '                ReDim ByteArray(lDataSize)
    '                For i = 1 To lDataSize
    '                    ByteArray(i) = Asc(Mid(value, i, 1))
    '                Next
    '                rtn = RegSetValueExB(hKey, Entry, 0, REG_BINARY, ByteArray(1), lDataSize) 'write the value
    '                If Not rtn = ERROR_SUCCESS Then 'if the was an error writting the value
    '                    If DisplayErrorMsg = True Then 'if the user want errors displayed
    '                        MsgBox(ErrorMsg(rtn)) 'display the error
    '                    End If
    '                End If
    '                rtn = RegCloseKey(hKey) 'close the key
    '            Else 'if there was an error opening the key
    '                If DisplayErrorMsg = True Then 'if the user wants errors displayed
    '                    MsgBox(ErrorMsg(rtn)) 'display the error
    '                End If
    '            End If
    '        End If
    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "XOREncryption: " & ex.tostring)
    '        Return ""
    '    End Try

    'End Function


    Private Function GetBinaryValue(ByRef SubKey As String, ByRef Entry As String) As String

        Try
            Call ParseKey(SubKey, MainKeyHandle)

            If MainKeyHandle Then
                rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_READ, hKey) 'open the key
                If rtn = ERROR_SUCCESS Then 'if the key could be opened
                    lBufferSize = 1
                    rtn = RegQueryValueEx(hKey, Entry, 0, REG_BINARY, CStr(0), lBufferSize) 'get the value from the registry
                    sBuffer = Space(lBufferSize)
                    rtn = RegQueryValueEx(hKey, Entry, 0, REG_BINARY, sBuffer, lBufferSize) 'get the value from the registry
                    If rtn = ERROR_SUCCESS Then 'if the value could be retreived then
                        rtn = RegCloseKey(hKey) 'close the key
                        'UPGRADE_WARNING: Couldn't resolve default property of object GetBinaryValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                        Return sBuffer 'return the value to the user
                    Else 'otherwise, if the value couldnt be retreived
                        'UPGRADE_WARNING: Couldn't resolve default property of object GetBinaryValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'

                        If DisplayErrorMsg = True Then 'if the user wants to errors displayed
                            MsgBox(ErrorMsg(rtn)) 'display the error to the user
                        End If
                        Return "Error" 'return Error to the user
                    End If
                Else 'otherwise, if the key couldnt be opened
                    'UPGRADE_WARNING: Couldn't resolve default property of object GetBinaryValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'

                    If DisplayErrorMsg = True Then 'if the user wants to errors displayed
                        MsgBox(ErrorMsg(rtn)) 'display the error to the user
                    End If

                    Return "Error" 'return Error to the user
                End If
            Else
                Return ""
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetBinaryValue: " & ex.ToString)
            Return ""
        End Try

    End Function

    Private Sub DeleteKey(ByRef Keyname As String)

        Try
            Call ParseKey(Keyname, MainKeyHandle)

            If MainKeyHandle Then
                rtn = RegOpenKeyEx(MainKeyHandle, Keyname, 0, KEY_WRITE, hKey) 'open the key
                If rtn = ERROR_SUCCESS Then 'if the key could be opened then
                    rtn = RegDeleteKey(hKey, Keyname) 'delete the key
                    rtn = RegCloseKey(hKey) 'close the key
                End If
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "DeleteKey: " & ex.ToString)
        End Try

    End Sub

    Private Function GetMainKeyHandle(ByRef MainKeyName As String) As Integer

        Const HKEY_CLASSES_ROOT As Integer = &H80000000
        Const HKEY_CURRENT_USER As Integer = &H80000001
        Const HKEY_LOCAL_MACHINE As Integer = &H80000002
        Const HKEY_USERS As Integer = &H80000003
        Const HKEY_PERFORMANCE_DATA As Integer = &H80000004
        Const HKEY_CURRENT_CONFIG As Integer = &H80000005
        Const HKEY_DYN_DATA As Integer = &H80000006

        Try
            Select Case MainKeyName
                Case "HKEY_CLASSES_ROOT"
                    Return HKEY_CLASSES_ROOT
                Case "HKEY_CURRENT_USER"
                    Return HKEY_CURRENT_USER
                Case "HKEY_LOCAL_MACHINE"
                    Return HKEY_LOCAL_MACHINE
                Case "HKEY_USERS"
                    Return HKEY_USERS
                Case "HKEY_PERFORMANCE_DATA"
                    Return HKEY_PERFORMANCE_DATA
                Case "HKEY_CURRENT_CONFIG"
                    Return HKEY_CURRENT_CONFIG
                Case "HKEY_DYN_DATA"
                    Return HKEY_DYN_DATA
                Case Else
                    Return 0
            End Select
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetMainKeyHandle: " & ex.ToString)
            Return 0
        End Try
    End Function

    Private Function ErrorMsg(ByRef lErrorCode As Integer) As String

        'If an error does accurr, and the user wants error messages displayed, then
        'display one of the following error messages

        Try
            Select Case lErrorCode
                Case 1009, 1015
                    Return "The Registry Database is corrupt!"
                Case 2, 1010
                    Return "Bad Key Name"
                Case 1011
                    Return "Can't Open Key"
                Case 4, 1012
                    Return "Can't Read Key"
                Case 5
                    Return "Access to this key is denied"
                Case 1013
                    Return "Can't Write Key"
                Case 8, 14
                    Return "Out of memory"
                Case 87
                    Return "Invalid Parameter"
                Case 234
                    Return "There is more data than the buffer has been allocated to hold."
                Case Else
                    Return "Undefined Error Code:  " & Str(lErrorCode)
            End Select
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "ErrorMsg: " & ex.ToString)
            Return ""
        End Try

    End Function



    Public Function GetStringValue(ByRef SubKey As String, ByRef Entry As String) As Object
        'Dim returnString As String

        'Try
        '    Call ParseKey(SubKey, MainKeyHandle)

        '    'Dim key2 As Microsoft.Win32.RegistryKey
        '    'key2 = Microsoft.Win32.Registry.LocalMachine.OpenSubKey("SOFTWARE\Microsoft\Windows\CurrentVersion\SysRun", True)
        '    ''XORDecryption("AbRaCaDaBrA", key2.GetValue("nr"))
        '    'MessageBox.Show(XORDecryption("beforephone", key2.GetValue("service")))
        '    'Return XORDecryption("beforephone", key2.GetValue("service"))
        '    'key2.Close()

        '    returnString = ""
        '    If MainKeyHandle Then
        '        rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_READ, hKey) 'open the key
        '        If rtn = ERROR_SUCCESS Then 'if the key could be opened then
        '            sBuffer = Space(255) 'make a buffer
        '            lBufferSize = Len(sBuffer)
        '            rtn = RegQueryValueEx(hKey, Entry, 0, REG_SZ, sBuffer, lBufferSize) 'get the value from the registry
        '            If rtn = ERROR_SUCCESS Then 'if the value could be retreived then
        '                rtn = RegCloseKey(hKey) 'close the key
        '                sBuffer = Trim(sBuffer)
        '                returnString = Left(sBuffer, Len(sBuffer) - 1) 'return the value to the user
        '            Else 'otherwise, if the value couldnt be retreived
        '                'UPGRADE_WARNING: Couldn't resolve default property of object GetStringValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'

        '                If DisplayErrorMsg = True Then 'if the user wants errors displayed then
        '                    MsgBox(ErrorMsg(rtn)) 'tell the user what was wrong
        '                End If
        '                returnString = "Error" 'return Error to the user
        '            End If
        '        Else 'otherwise, if the key couldnt be opened
        '            'UPGRADE_WARNING: Couldn't resolve default property of object GetStringValue. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'

        '            If DisplayErrorMsg = True Then 'if the user wants errors displayed then
        '                MsgBox(ErrorMsg(rtn)) 'tell the user what was wrong
        '            End If
        '            returnString = "Error" 'return Error to the user
        '        End If
        '    End If

        'Return returnString

        On Error GoTo ErrorHandler

        'Debug.Print("GetStringValue: " + SubKey + "\" + Entry + ": read key...")
        Dim RETURNED_VALUE As Object = Registry.GetValue(SubKey, Entry, "")

        'Debug.Print("GetStringValue: " + SubKey + "\" + Entry + ":" + RETURNED_VALUE.ToString())
        Return RETURNED_VALUE

        Exit Function
ErrorHandler:
        Call clsComLog.ErrorLogWrite("ERR", "GetStringValue: " & Err.Number & "  " & Err.Description & "  " & Erl())
        Return ""

        'Catch ex As Exception
        '    Call clsComLog.ErrorLogWrite("ERR", "GetStringValue: " & ex.ToString)
        '    Return ""
        'End Try
    End Function

    Private Sub ParseKey(ByRef Keyname As String, ByRef Keyhandle As Integer)

        Try
            rtn = InStr(Keyname, "\") 'return if "\" is contained in the Keyname

            If Left(Keyname, 5) <> "HKEY_" Or Right(Keyname, 1) = "\" Then 'if the is a "\" at the end of the Keyname then
                MsgBox("Incorrect Format:" & Chr(10) & Chr(10) & Keyname) 'display error to the user
                Exit Sub 'exit the procedure
            ElseIf rtn = 0 Then  'if the Keyname contains no "\"
                Keyhandle = GetMainKeyHandle(Keyname)
                Keyname = "" 'leave Keyname blank
            Else 'otherwise, Keyname contains "\"
                Keyhandle = GetMainKeyHandle(Left(Keyname, rtn - 1)) 'seperate the Keyname
                Keyname = Right(Keyname, Len(Keyname) - rtn)
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "ParseKey: " & ex.ToString)
        End Try
    End Sub

    Public Sub CreateKey(ByRef SubKey As String)

        Try
            Call ParseKey(SubKey, MainKeyHandle)

            If MainKeyHandle Then
                rtn = RegCreateKey(MainKeyHandle, SubKey, hKey) 'create the key
                If rtn = ERROR_SUCCESS Then 'if the key was created then
                    rtn = RegCloseKey(hKey) 'close the key
                End If
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CreateKey: " & ex.ToString)
        End Try
    End Sub

    Public Sub SetStringValue(ByRef SubKey As String, ByRef Entry As String, ByRef value As String)

        Try
            Call ParseKey(SubKey, MainKeyHandle)

            If MainKeyHandle Then
                rtn = RegOpenKeyEx(MainKeyHandle, SubKey, 0, KEY_WRITE, hKey) 'open the key
                If rtn = ERROR_SUCCESS Then 'if the key was open successfully then
                    rtn = RegSetValueEx(hKey, Entry, 0, REG_SZ, value, Len(value)) 'write the value
                    If Not rtn = ERROR_SUCCESS Then 'if there was an error writting the value
                        If DisplayErrorMsg = True Then 'if the user wants errors displayed
                            MsgBox(ErrorMsg(rtn)) 'display the error
                        End If
                    End If
                    rtn = RegCloseKey(hKey) 'close the key
                Else 'if there was an error opening the key
                    If DisplayErrorMsg = True Then 'if the user wants errors displayed
                        MsgBox(ErrorMsg(rtn)) 'display the error
                    End If
                End If
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SetStringValue: " & ex.ToString)
        End Try
    End Sub


    '**********************************************************************************************************
    '**********************************************************************************************************
    '*** http
    '**********************************************************************************************************
    '**********************************************************************************************************
    Public Sub retrieveLccInfo_Web(ByRef retrieveAnyway As Boolean)
        Dim l_fName As String = "retrieveLccInfo_Web()"

        Dim preText As String = String.Empty
        Dim hardware As String = String.Empty
        Dim postText As String = String.Empty

        Dim queryString As String = String.Empty

        Dim responseText As String = String.Empty
        Try
            If retrieveAnyway = False Then Exit Sub
            If secOldMode = True Then Exit Sub


            preText = "0123456789"
            Application.GlobalVariables.UserInfo.CustomerNR = getStringValueFromRegistry(regKeyPath_CustomerNR, regTitle_CustomerNR, 8)
            hardware = getHardwareValueForCheck()
            postText = "0123456789"

            queryString = preText & Application.GlobalVariables.UserInfo.CustomerNR & "|" &
                          hardware & "|" &
                          Application.GlobalVariables.AppInfo.AppName & ";" &
                          Application.GlobalVariables.AppInfo.AppVersion & ";" &
                          Application.GlobalVariables.UserInfo.UserName & ";" &
                          Application.GlobalVariables.UserInfo.ComputerName & ";" &
                          My.Computer.Info.OSFullName & ";" &
                          Application.GlobalVariables.AppInfo.OSBuild & "|" &
                          "itt_lesz_valami_2" & "|" &
                          postText

            'MessageBox.Show("****************queryString******************")
            'MessageBox.Show(queryString)

            queryString = XOREncryption("afterphone", queryString)

            Dim objHTTPRequest As System.Net.HttpWebRequest = DirectCast(System.Net.WebRequest.Create(webUrlCheck + "check=" & queryString), System.Net.HttpWebRequest)
            objHTTPRequest.Method = "POST"

            Dim varResponseString As String = String.Empty

            Try
                Using objWebResponse As System.Net.WebResponse = objHTTPRequest.GetResponse()
                    Using streamData As System.IO.Stream = objWebResponse.GetResponseStream()
                        Using rdStream As System.IO.StreamReader = New System.IO.StreamReader(streamData)
                            varResponseString = rdStream.ReadToEnd()
                        End Using
                    End Using
                End Using

                debugInfo("received responseText", varResponseString)

                responseText = XORDecryption("AbRaCaDaBrA", varResponseString)
                debugInfo("decrypted responseText", responseText)

                If processResponseText(responseText) = True Then
                    ' store licence info
                    debugInfo("lccEndDate", "" & lccEndDate)
                    debugInfo("lccDaysRemain", "" & lccDaysRemain)
                    debugInfo("lccNowTime", "" & lccNowTime)

                    storeLicenceInfo()
                Else
                    debugInfo("Report error", "Can't process responsetext")
                End If
            Catch ex As System.Net.WebException
                debugInfo("Report error Winhttp", "")
                debugInfo("Status", CStr(ex.Status))
            End Try

            objHTTPRequest = Nothing
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex.ToString(), ex)
        End Try
    End Sub

    Private Function processResponseText(ByVal selText As String) As Boolean

        Dim tmpString As String
        Dim strPos As Short

        Try
            ' license end
20:         tmpString = selText
30:         strPos = InStr(1, tmpString, "#####")
40:         If strPos = 0 Then
                Return False
                Exit Function
            End If

50:         tmpString = Mid(tmpString, strPos)
60:         tmpString = Replace(tmpString, "#####", "")

70:         strPos = InStr(1, tmpString, "&&&&&")
80:         If strPos = 0 Then
                Return False
                Exit Function
            End If

90:         tmpString = Left(tmpString, strPos - 1)
100:        tmpString = Replace(tmpString, "&&&&&", "")

110:        lccEndDate = tmpString

            ' days remain
120:        tmpString = selText
130:        strPos = InStr(1, tmpString, "<<<<<")
140:        If strPos = 0 Then
                Return False
                Exit Function
            End If

150:        tmpString = Mid(tmpString, strPos)
160:        tmpString = Replace(tmpString, "<<<<<", "")

170:        strPos = InStr(1, tmpString, ">>>>>")
180:        If strPos = 0 Then
                Return False
                Exit Function
            End If

190:        tmpString = Left(tmpString, strPos - 1)
200:        tmpString = Replace(tmpString, ">>>>>", "")

210:        lccDaysRemain = Val(tmpString)

            ' current time
220:        tmpString = selText
230:        strPos = InStr(1, tmpString, "[[[[[")
240:        If strPos = 0 Then
                Return False
                Exit Function
            End If

250:        tmpString = Mid(tmpString, strPos)
260:        tmpString = Replace(tmpString, "[[[[[", "")

270:        strPos = InStr(1, tmpString, "]]]]]")
280:        If strPos = 0 Then
                Return False
                Exit Function
            End If

290:        tmpString = Left(tmpString, strPos - 1)

300:        lccNowTime = tmpString

310:        Return True

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "processResponseText: " & ex.ToString)
            Return False
        End Try
    End Function

    '******************************************************************************************
    '*** check if retrieved today
    '******************************************************************************************
    Public Function checkIfLicenceInfoIsNotStoredToday() As Boolean

        Dim secFile As String

        Try
            secFile = defCommonDataPath & "\radio_updated.sav"

            If checkFileModifiedDate_Security(secFile) = FormatDateTime(Today, DateFormat.ShortDate) Then
                Return False
            Else
                Return True
            End If

            'Debug.Print("checkIfLicenceInfoIsNotStoredToday: " & checkIfLicenceInfoIsNotStoredToday)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkIfLicenceInfoIsNotStoredToday: " & ex.ToString)
            Return False
        End Try
    End Function


    '******************************************************************************************
    '*** store
    '******************************************************************************************
    Private Sub storeLicenceInfo()

        Dim actualNR As Short
        Dim fileWhereToStore_NR As String
        Dim fileWhereToStore_Real As String

        Try
            fileWhereToStore_NR = defCommonDataPath & "\radio_updated.sav"

            actualNR = setWhereToNrValue()
            WriteStringToFile_Security(fileWhereToStore_NR, Str(actualNR))

            fileWhereToStore_Real = getLccFileByNr(actualNR)
            debugInfo("WhereToStore", fileWhereToStore_Real)

            WriteStringToFile_Security(fileWhereToStore_Real, XOREncryption(getEncCodeFromStoreNR(actualNR), lccEndDate))

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "storeLicenceInfo: " & ex.ToString)
        End Try
    End Sub

    '******************************************************************************************
    '*** retrieve
    '******************************************************************************************
    Public Function retrieveLccInfo_Local() As String

        Dim actualNR As Short
        Dim fileWhereToStore_NR As String
        Dim fileWhereToStore_Real As String

        Try
            fileWhereToStore_NR = defCommonDataPath & "\radio_updated.sav"

            If secOldMode = True Or sFileExist2(fileWhereToStore_NR) = False Then
                Return ""
                Exit Function
            End If


            actualNR = checkNumeric(ReadingStringFromFile_Security(fileWhereToStore_NR))
            'Debug.Print "retrieveLccInfoFromWeb: " & actualNR
            fileWhereToStore_Real = getLccFileByNr(actualNR)

            If sFileExist2(fileWhereToStore_Real) = False Then
                Return ""
                Exit Function
            End If

            retrieveLccInfo_Local = XORDecryption(getEncCodeFromStoreNR(actualNR), ReadingStringFromFile_Security(fileWhereToStore_Real))
            debugInfo("LccInfo", retrieveLccInfo_Local)

            ' set it global
            'lccEndDate = "2012-10-08"
            lccEndDate = retrieveLccInfo_Local
            Return retrieveLccInfo_Local

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "retrieveLccInfo_Local: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function showLccInfoFormatted(ByVal showLabel As Label) As String
        Dim nowDate As Date

        Try

            ' reset for any case
20:         showLabel.Dispatch(Sub(p) p.Content = "")
30:         nowDate = CDate(DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"))

40:         If secOldMode = True Then
50:             showLabel.Content = ""
                Return ""
60:             Exit Function
70:         End If

            'showString = DateDifferenceSecurity(nowDate, lccExpirationDate)
80:         showLabel.Dispatch(Sub(p) p.Content = Application.Current.FindResource("com_exp_163") & ": " & FormatDateTime(CDate(lccEndDate), DateFormat.ShortDate))
            Return showLabel.Dispatch(Function(p) p.Content())
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "showLccInfoFormatted: " & ex.ToString)
            Return ""
        End Try
    End Function

    '    Private Function DateDifferenceSecurity(ByRef dtdate1 As Date, Optional ByRef dtdate2 As Date = #12:00:00 AM#) As String
    '        On Error GoTo ErrorHandler

    '        Dim strYears As String
    '        Dim strMonths As String
    '        Dim strDays As String
    '        Dim strHours As String
    '        Dim strMinutes As String

    '        'UPGRADE_WARNING: DateDiff behavior may be different. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6B38EC3F-686D-4B2E-B5A5-9E8E7A762E32"'
    '        strMinutes = CStr(DateDiff(Microsoft.VisualBasic.DateInterval.Minute, dtdate1, dtdate2))

    '        strHours = CStr(CDbl(strMinutes) \ 60)
    '        strDays = CStr(CDbl(strHours) \ 24)
    '        strYears = CStr(CDbl(strDays) \ 365)

    '        ' get remaining minutes
    '        strMinutes = CStr(CDbl(strMinutes) - (CDbl(strHours) * 60))

    '        ' get the remaining hours
    '        strHours = CStr(CDbl(strHours) - (CDbl(strDays) * 24))

    '        'Get the remaining Days
    '        strDays = CStr(CDbl(strDays) - (CDbl(strYears) * 365))

    '        'Get number of months
    '        strMonths = CStr(CDbl(strDays) \ 30)



    '        If CDbl(strHours) < 0 Or CDbl(strMinutes) < 0 Then
    '            'sysCaptions_common_expression (163)
    '            DateDifferenceSecurity = "-" & sysCaptions_common_warning(43)
    '        Else
    '            DateDifferenceSecurity = "+" & sysCaptions_common_expression(161) & ": " & GetThisLangText(sysCaptions_common_expression(162), strYears & "|" & strMonths & "|" & strDays & "|" & strHours & "|" & strMinutes)
    '        End If

    '        'strYears & " Year(s) " & strMonths & " Month(s) " & strDays & " Day(s) " & strHours & " Hours " & strMinutes & " Minutes"


    '        Exit Function
    'ErrorHandler:
    '        Call clsComLog.ErrorLogWrite("ERR", "DateDifferenceSecurity: " & Err.Number & "  " & Err.Description)
    '    End Function

    Public Function checkLicenceDifference(ByRef callerIS As String, ByRef toNotify As Boolean) As Boolean

        'lccEndDate
        Dim todayDate As String
        Dim returnValue As Boolean

        Try
            If secOldMode = True Then
                Return True
                Exit Function
            End If

            todayDate = DateTime.Now.ToString("yyyy-MM-dd")

            If (todayDate > lccEndDate) Then
                returnValue = False

                If toNotify = True Then
                    MsgBox(Application.Current.FindResource("com_wrn_042"), MsgBoxStyle.Critical, defApplicationName)
                End If
            Else
                returnValue = True
            End If

            Return returnValue
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkLicenceDifference: " & ex.ToString)
            Return False
        End Try
    End Function

    Private Function getEncCodeFromStoreNR(ByVal selNr As Short) As String

        Dim i As Short
        Dim resultString As String

        Try
            resultString = ""
            For i = 1 To 8
                resultString = resultString & Format(selNr, "00")
            Next i

            Return resultString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setWhereToNrValue: " & ex.ToString)
            Return ""
        End Try
    End Function

    Private Function setWhereToNrValue() As Short

        Dim tmpRes As Short
        Dim lowValue As Short
        Dim highValue As Short

        Try
            Randomize()

            lowValue = 1
            highValue = 20

            tmpRes = highValue - lowValue + 1
            tmpRes = Int(tmpRes * Rnd())
            tmpRes = tmpRes + lowValue

            ' for any case
            If tmpRes < lowValue Then tmpRes = lowValue
            If tmpRes > highValue Then tmpRes = highValue

            Return tmpRes
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setWhereToNrValue: " & ex.ToString)
            Return 0
        End Try
    End Function

    Private Function getLccFileByNr(ByRef selNr As Short) As String
        Dim returnString As String

        Try
            Select Case selNr
                Case 1
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 2
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 3
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 4
                    returnString = defCommonPath & "\42ver\NEWS\NEWS.ver"
                Case 5
                    returnString = defCommonPath & "\42ver\PLAYER\PLAYER.ver"
                Case 6
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 7
                    returnString = defCommonPath & "\42ver\COMMERCIALS\COMMERCIALS.ver"
                Case 8
                    returnString = defCommonPath & "\42ver\SIMPLECLX\SIMPLECLX.ver"
                Case 9
                    returnString = defCommonPath & "\42ver\EDITOR\EDITOR.ver"
                Case 10
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 11
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 12
                    returnString = defCommonPath & "\42ver\COMMERCIALS\COMMERCIALS.ver"
                Case 13
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 14
                    returnString = defCommonPath & "\42ver\EDITOR\EDITOR.ver"
                Case 15
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 16
                    returnString = defCommonPath & "\42ver\SIMPLECLX\SIMPLECLX.ver"
                Case 17
                    returnString = defCommonPath & "\42ver\EDITOR\EDITOR.ver"
                Case 18
                    returnString = defCommonPath & "\42ver\NEWS\NEWS.ver"
                Case 19
                    returnString = defCommonPath & "\42ver\ADMINTOOLS\ADMINTOOLS.ver"
                Case 20
                    returnString = defCommonPath & "\42ver\PLAYER\PLAYER.ver"
                Case Else
                    returnString = ""
            End Select

            Return returnString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getLccFileByNr: " & ex.ToString)
            Return ""
        End Try
    End Function

    '    Private Function simulateCheckAnswer() As String
    '        On Error GoTo ErrorHandler

    '        Dim answerText As String
    '        'AbRaCaDaBrA

    '        answerText = "" & "~u@ec?`Upr?9WLZ??aw?Y^\QI?;?*`>?b^6?DPET??mCg4<0?J?Gh?{8o??}?M?>i?l^fdN??j`?k3tzHq?1??y5K|B??vnR#####&&&&&`>ZI^O?o?c@7y?`s?g*a2Y;?|wCe??B?nQRr?K0>?U??W\qD?MS?5m?N?1~L?kdlEPi?b{^???h??6j??p?94H?e?G;fy71?k?s?5?LF??<??mN~?h?j{?z?^`??JUoC}?n?BVP>?lA^a?8Wh?F^1Rm>3Hv9?^?Y?N???B?0n`????`r?l??k?C*t7?dyj?f`G?\?o@{???D06b?eZl?M?`Kg??@>i???aG?rC7R1j^?^`?V?AN" & "TRCS?se?{G?sb^?T?iyYP?>?S|Bl?;?M^U^?1I?VuGq??oJ`?A?e???>fm?j?k9Z~?8<?K\3H6}??QDcvRFn`??*?W?r`L?wzd?5E?N{?t?27???EoA{?nZ>u?5y?|lr???R>L;1JHq????z??cOK2?e\tw`^Wsh>?47t<<<<<>>>>>??R?V>?W?FI?wJ\C?K?;1tA|5`?h@?8??YN?f?e???ga?Z??6oq?z?rcG`Bks?E^9jAH?S{pQ??}2?~?<^?lTO?y?uvb?4m`>*?O@??<?8Hp2b*Iw?}1?^Am?sCy?jPvq^{5t?>;ofz\4FN?~Z??ĺ??D??KR??e?r?UGEVahc?i?QS" & "?6M?Ynd?0k|?Lg?^93?`Ti???`?Aa?s??n?\?pQh0*C@KWU>?1t}?7?k?j{J?6vr8???By2?bC?Q^??a?ndz\O?|<?qt?1?H@D?{?9?^?ijRVEU}`ZI?S?w?3>?KT?o??;`7c?mF?0?GW?P?L??k4g??h5Nl?>D?Q??f???`AP0??t4K?>Zc;*?g?~VJu`qw>aH8U?S?E?9{h?Yjb|@?z?^3`?}?i?ykL9Oo?^YTg?`Dj???O???7k?r?I?L?vB6Tqo\?G?d@?yF4CY??^~R?3u2W???Hf{c?V*>?bKgSw?}?z0JZ??[[[[[2012-09-21 19:34:59]]]]]?Td?WI?t?1Mo?" & "???JYA^{}^5?sE?R?*P?w?DGL@n??ykH??Nr`?8?m;a?FO??^\`eZh>?Kv~z?ifl???Ujb|`9SQ4?B"

    '        simulateCheckAnswer = answerText

    '        Exit Function
    'ErrorHandler:
    '        Call clsComLog.ErrorLogWrite("ERR", "simulateCheckAnswer: " & Err.Number & "  " & Err.Description)
    '    End Function

    Public Sub debugInfo(ByRef selTitle As String, ByRef selText As String)
        Try
            clsComLog.CW(selTitle, selText, False, True, False)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("ERR", "debugInfo: " & ex.ToString)
        End Try
    End Sub

    Public Sub saveCustomerNRIfNotStored()
        Dim l_fname As String = "saveCustomerNRIfNotStored()"

        Dim thisValueInDatabase As String = String.Empty

        Dim missingInRegistry As Boolean = False
        Dim missingInDatabase As Boolean = False


        Try
            If secOldMode = True Then Exit Sub

            ' check local stored
            Application.GlobalVariables.UserInfo.CustomerNR = getStringValueFromRegistry(regKeyPath_CustomerNR, regTitle_CustomerNR, 8)
            If Len(Application.GlobalVariables.UserInfo.CustomerNR) = 0 Then missingInRegistry = True
            'debugInfo "thisValueInRegistry", thisValueInRegistry

            ' check customer number in the database
            thisValueInDatabase = getLicenceCustomerID()
            If String.IsNullOrWhiteSpace(thisValueInDatabase) = True Then missingInDatabase = True

            If missingInRegistry = False And missingInDatabase = True Then

                Dim l_newCustomerNRTbl As New TblStrLicenceInfo()
                l_newCustomerNRTbl.CustomerNR = Application.GlobalVariables.UserInfo.CustomerNR
                l_newCustomerNRTbl.TCreated = NormalToUnix(NowToStringForUnixTime(Now))
                l_newCustomerNRTbl.TComputer = defComputerName
                l_newCustomerNRTbl.CommitChangesToDb(Application.GlobalVariables.DBHelper)

            ElseIf missingInRegistry = True And missingInDatabase = False Then

                'debugInfo "saveCustomerNRIfNotStored", "customer info exists in database"
                CreateKey(regKeyPath_CustomerNR)
                SetStringValue(regKeyPath_CustomerNR, regTitle_CustomerNR, thisValueInDatabase)
            ElseIf missingInRegistry = True And missingInDatabase = True Then

                'debugInfo "saveCustomerNRIfNotStored", "no customer info neither in registry or database"
                Exit Sub
            End If

            ' case first app started first time
            Dim fileWhereToStore_NR As String
            fileWhereToStore_NR = defCommonDataPath & "\radio_updated.sav"
            If sFileExist2(fileWhereToStore_NR) = False AndAlso Not defIsStandalone Then retrieveLccInfo_Web(True)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
        End Try
    End Sub

    'random time generation,
    Public Function generateRandomTime() As String

        Dim nowTimeInSecs As Integer
        Dim resultTimeInSecs As Integer

        Dim intHour As Short
        Dim minutes As Short

        Dim resultTimeInString As String

        resultTimeInString = ""
        Try
            nowTimeInSecs = TimeToSeconds(TimeOfDay)

            Randomize() ' Initialize random-number generator.
            intHour = Int(6 * Rnd())
            minutes = Int((59 * Rnd()) + 1) ' Generate random value between 1 and 6.

            resultTimeInSecs = nowTimeInSecs + (3600 * intHour) + (60 * minutes)
            resultTimeInString = SecondsToTime(resultTimeInSecs)

            Return resultTimeInString

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "generateRandomTime: " & ex.ToString)
            Return ""
        End Try

    End Function

    Private Sub notifyPlayer()
        '        On Error GoTo ErrorHandler

        '        Debug.Print("notifyPlayer arrived")
        '        'UPGRADE_ISSUE: Control askQuestionPlayer could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
        '        'Egyelőre nincs felhasználva.
        '        'Call selSecurityNotifyForm.askQuestionPlayer(sysCaptions_common_warning(42), "")

        '        Exit Sub
        'ErrorHandler:
        '        Call clsComLog.ErrorLogWrite("ERR", "notifyPlayer: " & Err.Number & "  " & Err.Description & Erl())
    End Sub

    Public Sub actOnLicenceTimer(Optional ByRef isPlayer As Boolean = False)

        Dim nowFormattedTime As String

        If secOldMode = True Then Exit Sub

        Try
            nowFormattedTime = Format(TimeOfDay, "HH:nn:ss")
            ' check web
            If Len(lccNextCheckTime_Web) = 0 Then
                lccNextCheckTime_Web = generateRandomTime()
            End If

            If nowFormattedTime = lccNextCheckTime_Web Then
                If isPlayer = False Then
                    ' if outdated, retrieve anyway
                    'If checkLicenceDifference(defApplicationName, False) = False Then
                    'retrieveLccInfo_Web True
                    'Else
                    retrieveLccInfo_Web(checkIfLicenceInfoIsNotStoredToday)
                    'End If
                End If

                lccNextCheckTime_Web = generateRandomTime()

                If isPlayer = True Then
                    If checkLicenceDifference(defApplicationName, False) = False Then notifyPlayer()
                End If
            End If

            ' local
            If Len(lccNextCheckTime_Local) = 0 Then
                lccNextCheckTime_Local = generateRandomTime()
            End If

            If nowFormattedTime = lccNextCheckTime_Local Then
                retrieveLccInfo_Local()
                lccNextCheckTime_Local = generateRandomTime()
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "actOnLicenceTimer: " & ex.ToString)
        End Try
    End Sub

End Module
