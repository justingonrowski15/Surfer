Option Strict Off
Option Explicit On
Imports System.Data.SqlClient
Imports _42NET.Common.Database.d42DatabaseTables
Imports _42NET.Common.Database.d42StructureTables
Imports _42NET.Common.Database.Helper

Module modComUsers
    Public boolDatabaseCheckWasUnsuccessfull As Boolean = False

    'UPGRADE_WARNING: Lower bound of array jobNameArray was changed from 1 to 0. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="0F1C9BE1-AF9D-476E-83B1-17D43BECFF20"'
    Public jobNameArray(12) As String
    'UPGRADE_WARNING: Lower bound of array permissionArray was changed from 1 to 0. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="0F1C9BE1-AF9D-476E-83B1-17D43BECFF20"'
    Public permissionArray(12) As String

    '*************************************************************************************
    '*************************************************************************************
    '***
    '*************************************************************************************
    '*************************************************************************************
    Private Structure permItem
        Dim userID As Short
        Dim permission As Short
    End Structure

    Public Function GetUserAD(ByVal selUserLogonName As String, ByVal selUserPassword As String) As Short

        Dim objRootDSE As ActiveDs.IADs
        Dim strDomain As String
        Dim sDomainADsPath As String

        Dim conn As New ADODB.Connection
        Dim rs As ADODB.Recordset

        Try
            ' Get Domain name from RootDSE object.
            objRootDSE = GetObject("LDAP://RootDSE")
            strDomain = objRootDSE.Get("DefaultNamingContext")

            sDomainADsPath = "LDAP://" & strDomain

            conn = CreateObject("ADODB.Connection")
            conn.Provider = "ADSDSOObject"
            'conn.Properties("ADSI Flag").Value = ActiveDs.__MIDL___MIDL_itf_ads_0000_0018.ADS_SECURE_AUTHENTICATION '      __MIDL___MIDL_itf_ads_0000_0018.ADS_SECURE_AUTHENTICATION ' .__MIDL___MIDL_itf_ads_0000_0000_0018.ADS_SECURE_AUTHENTICATION

            conn.Properties("ADSI Flag").Value = ActiveDs.__MIDL___MIDL_itf_ads_0000_0000_0018.ADS_SECURE_AUTHENTICATION

            conn.Properties("User ID").Value = selUserLogonName
            conn.Properties("Password").Value = selUserPassword
            'conn.Properties("Encrypt Password") = True
            conn.Open("Active Directory Provider")

            rs = New ADODB.Recordset
            rs = conn.Execute("SELECT name FROM '" & sDomainADsPath & "' WHERE objectClass='user' AND sAMAccountName='" & selUserLogonName & "'")

            If rs.RecordCount > 0 Then
                Return 1
            Else
                Return 0
            End If

            rs.Close()
            conn.Close()

            rs = Nothing
            conn = Nothing

        Catch ex As Exception
            rs = Nothing
            conn = Nothing
            If Err.Number = -2147023541 Then
                ' automation error, means there is no AD server
                Return -1
            Else
                Call clsComLog.ErrorLogWrite("COM - ERR", "GetUserAD: " & Err.Description & " " & Err.Number & " " & Err.ToString)
                Return 0
            End If
        End Try
    End Function

    Public Function getUserAuthMode(ByVal login As String) As Short

        Dim i As Long
        Dim thisUserGroupID As Integer
        Dim AnswerValue As Short

        Try

            Dim l_usersLst As List(Of TblStrUsers) = Application.GlobalVariables.UsersRs.Records.Values.Where(Function(x) x.Login = login AndAlso x.IsCurrent = 1).ToList()

            If l_usersLst.Count > 0 Then
                currentUserID = l_usersLst(0).Id
                currentUser = l_usersLst(0).Name
                currentLogin = l_usersLst(0).Login
                Application.GlobalVariables.UserInfo.UserId = currentUserID
                Application.GlobalVariables.UserInfo.UserName = currentUser
                Application.GlobalVariables.UserInfo.LoginName = currentLogin
                currentUserRadioOwner = l_usersLst(0).Station

                Dim userGroupCommandArrayPublic As List(Of String) = l_usersLst(0).UserGroupCommand.Split("|").ToList()

                For i = 0 To userGroupCommandArrayPublic.Count - 1
                    Integer.TryParse(userGroupCommandArrayPublic(i), thisUserGroupID)

                    If thisUserGroupID > 0 Then
                        If Application.GlobalVariables.UserGroupsRs.GetRecord(thisUserGroupID).AuthMode = 1 Then
                            AnswerValue = 1
                            Exit For
                        End If
                    End If
                Next i
            Else
                AnswerValue = -1
            End If

            'AnswerValue = 1 existing user with AD group
            'AnswerValue = 0 existing user with non AD group
            'AnswerValue = -1 non existing user

        Catch ex As Exception
            AnswerValue = -1
            If Err.Number = -2147023541 Then
                ' automation error, means there is no AD server
            Else
                Call clsComLog.ErrorLogWrite("COM - ERR", "getUserAuthMode: " & Err.Description & " " & Err.Number & " " & Erl())
            End If
        End Try
        Return AnswerValue
    End Function

    Public Function GetUser(ByRef login As String, ByRef Password As String) As Boolean

        Dim l_fname As String = "GetUser(): "

        Dim cLogin As String = String.Empty
        Dim cPassword As String = String.Empty

        Dim AuthModeAnswer As Short = 0
        Dim AdAnswer As Short = 0

        Dim l_returnValue As Boolean = False

        Try
            cLogin = Trim(login)
            cPassword = Trim(Password)

            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          "INFO: Checking authorisation mode for user : " & cLogin)
            AuthModeAnswer = getUserAuthMode(cLogin)
            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          "INFO: Authorisation mode for user : " & cLogin & " is: " & AuthModeAnswer.ToString())


            'AuthModeAnswer = 1 existing user with AD group
            'AuthModeAnswer = 0 existing user with non AD group
            'AuthModeAnswer = -1 non existing user


            If AuthModeAnswer = 1 Then
                ' user found in local database

                AdAnswer = GetUserAD(cLogin, cPassword)


                If AdAnswer = 1 Then


                    ' user found
                    'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
                    GetUser = True
                    Exit Function
                ElseIf AdAnswer = 0 Then
                    ' exitsing AD server, but user not found
                    'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
                    GetUser = False
                    Exit Function
                End If

            ElseIf AuthModeAnswer = -1 Then
                ' user not found in local database
                'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
                GetUser = False
                Exit Function
            End If

            ' if AdAnswer = -1 continue with local query

            ' this is hardcoded! password can be stored min. 5 characters
            If Len(cPassword) < 5 Then
                Select Case Len(cPassword)
                    Case 4
                        cPassword = cPassword & "0"
                    Case 3
                        cPassword = cPassword & "00"
                    Case 2
                        cPassword = cPassword & "000"
                    Case 1
                        cPassword = cPassword & "0000"
                End Select
            End If


            clsComLog.CW(l_fname, "INFO: Checking in the database, user : " & cLogin, False, True, False)

            Dim l_usersLst As List(Of TblStrUsers) = Application.GlobalVariables.UsersRs.Records.Values.Where(Function(x) x.Login = cLogin AndAlso x.IsCurrent = 1).ToList()

            If l_usersLst.Count > 0 AndAlso
                l_usersLst(0).Userpwd_hun = EncryptText(cPassword, "password") AndAlso
                l_usersLst(0).TDeleted = 0 Then
                clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname, "INFO: User found in database, user : " & currentUser)
                l_returnValue = True
            Else
                clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          "INFO: User not found in database, user : " & currentUser)
                l_returnValue = False
            End If


        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
        End Try
        Return l_returnValue

    End Function

    '    Public Function GetUserInAutoMode(ByRef selRadioID As Short) As Boolean

    '        Dim query As String
    '        Dim rs As ADODB.Recordset

    '        Dim cLogin As String

    '        Try
    '            ' check frm42netdatabaseconSQLStructures
    '20:         If checkSQLDatabase("structure") = False Then
    '30:             Call clsComLog.ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" & vbNewLine & " A rendszer adatbázis nem található!")
    '40:             'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '                rs = Nothing
    '                Return False
    '50:             Exit Function
    '60:         End If

    '70:         cLogin = Trim(defAutoLogin)

    '80:         query = "SELECT * FROM " & defUserTable & " WHERE " & defUserLogin & " = '" & cLogin & "'" & " AND " & defUserCurrent & " = 1"

    '90:         rs = New ADODB.Recordset
    '100:        rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient
    '110:        rs.Open(query, conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

    '120:        If rs.RecordCount > 0 Then
    '140:            currentUserID = rs.Fields(defUserTableID).Value
    '150:            currentUser = rs.Fields(defUserName).Value
    '160:            currentLogin = rs.Fields(defUserLogin).Value
    '170:            currentUserRadioOwner = selRadioID 'CLng(rs(defUserStation))
    '                Return True
    '180:        Else
    '200:            currentUserID = 0
    '210:            currentUser = "AUTO"
    '220:            currentLogin = "AUTO"
    '230:            currentUserRadioOwner = selRadioID
    '                Debug.Print("No auto user foud with name " & cLogin)
    '                Return False
    '240:        End If

    '250:        rs.Close()
    '260:        'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'


    '        Catch ex As Exception
    '            Call clsComLog.ErrorLogWrite("ERR", "GetUserInAutoMode: " & ex.ToString)
    '            CloseConnection("structure", False)
    '            Return False
    '        Finally
    '            rs = Nothing
    '        End Try
    '    End Function

    Public Sub loginCurrentUserNow()
        Dim l_fName As String = "loginCurrentUserNow()"

        Dim l_currentLogin As New TblStrCurrentLogins()
        Dim lngNowUnixTime As Long

        Try

            lngNowUnixTime = NormalToUnix(Now.ToString("yyyy.MM.dd HH:mm:ss"), "loginCurrentUserNow")

            l_currentLogin.CLoginTime = lngNowUnixTime
            l_currentLogin.CLoginID = currentUserID
            l_currentLogin.CAppID = defApplicationID
            l_currentLogin.CComputer = setDatabaseTextFieldNews(Environ("ComputerName"), 99)
            l_currentLogin.CIP = setDatabaseTextFieldNews(getFirstIPAddressFromHost, 20)
            l_currentLogin.CPort = Left(currentLoginServerPort, 4)
            l_currentLogin.CEnvUserName = setDatabaseTextFieldNews(Environ("UserName"), 39)
            l_currentLogin.CEnvDomain = setDatabaseTextFieldNews(Environ("UserDomain"), 39)
            l_currentLogin.CLastAction = lngNowUnixTime

            l_currentLogin.CommitChangesToDb(Application.GlobalVariables.DBHelper)

            currentLoginSessionID = l_currentLogin.Id


        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Sub logOutCurrentUserNow()
        Dim l_fName As String = "logOutCurrentUserNow()"

        Dim l_sqlParameter() As SqlParameter = {}
        Dim l_currentLoginsRS As New TblRecordSet(Of TblStrCurrentLogins)(Application.GlobalVariables.DBHelper)

        Try
            l_currentLoginsRS.Refresh()

            If l_currentLoginsRS.Records.ContainsKey(currentLoginSessionID) = True Then

                l_currentLoginsRS.Records(currentLoginSessionID).DeleteElementFromSQL(Application.GlobalVariables.DBHelper,
                                                                                      TblStrCurrentLogins.FldId,
                                                                                      currentLoginSessionID)

            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub requestLogoutFromAdmin(ByVal logoutData As String)
        Try
            AppLogSimple("login_admin_force_logout", 0, logoutData)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "requestLogoutFromAdmin: " & ex.ToString)
        End Try
    End Sub

    Public Sub setPermissionArray()

        Dim file_name As String
        Dim fnum As Integer
        Dim permSor As permItem
        Dim where As Integer

        Dim selJobID As Integer

        Try
            file_name = defCommonDataPath & "permissions" & ".per"
            If sFileExist2(file_name) = False Then createPermissionArrayFileOfNotExists()

            fnum = FreeFile()

            'UPGRADE_NOTE: Erase was upgraded to System.Array.Clear. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
            System.Array.Clear(permissionArray, 0, permissionArray.Length)

            FileOpen(fnum, file_name, OpenMode.Random, , , Len(permSor))

            'System.Windows.Forms.Application.DoEvents()
            Do While Not EOF(fnum)
                'System.Windows.Forms.Application.DoEvents()
                where = where + 1
                'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FileGet(fnum, permSor, where)

                selJobID = permSor.permission

                ' only valid lines
                If selJobID > 0 Then
                    permissionArray(selJobID) = permissionArray(selJobID) & "|" & permSor.userID
                End If
            Loop

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "readPermissions: " & ex.ToString)
        Finally
            FileClose(fnum)
        End Try
    End Sub

    Public Sub createPermissionArrayFileOfNotExists()

        Dim file_name As String
        Dim fnum As Integer
        Dim permSor As permItem
        Dim where As Integer

        Dim appID As Short

        Try

            file_name = defCommonDataPath & "permissions" & ".per"

            fnum = FreeFile()
            FileOpen(fnum, file_name, OpenMode.Random, , , Len(permSor))

            Do While Not EOF(fnum)
                where = where + 1
                'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FileGet(fnum, permSor, where)
            Loop

            For appID = 1 To 12
                where = where + 1
                permSor.userID = 1
                permSor.permission = appID
                'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FilePut(fnum, permSor, where)
            Next appID

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "createPermissionArrayFileOfNotExists: " & ex.ToString)
        Finally
            FileClose(fnum)
        End Try
    End Sub

    '*************************************************************************************
    '*************************************************************************************
    '***
    '*************************************************************************************
    '*************************************************************************************
    Public Sub SetJobs()
        Try

            jobNameArray(1) = "AdminTools"
            jobNameArray(2) = "Player"
            jobNameArray(3) = "PlaylistEditor"
            jobNameArray(4) = "Surfer"
            jobNameArray(5) = "StationCheck"
            jobNameArray(6) = "MusicScheduler"
            jobNameArray(7) = "NewMedia"
            jobNameArray(8) = "Commercials"
            jobNameArray(9) = "News"
            jobNameArray(10) = "SimpleCLX"
            jobNameArray(11) = "Reporter"
            jobNameArray(12) = "MAM"
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SetJobs: " & ex.ToString)
        End Try
    End Sub

    Public Function getThisJobID(ByRef jobName As String) As Integer

        Dim i As Short
        Dim jobFound As Boolean

        Try
            For i = 1 To 12
                If jobNameArray(i) = jobName Then
                    jobFound = True
                    Exit For
                End If
            Next i

            'UPGRADE_WARNING: Couldn't resolve default property of object getThisJobID. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            If jobFound = True Then
                Return i
            Else
                Return 0
            End If
            getThisJobID = i

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getThisJobID: " & ex.ToString)
            Return 0
        End Try
    End Function
End Module



'Module modComUsers_LogEvents

'    Private Structure appLogItemNew
'        Dim exactTime As Integer
'        <VBFixedString(50)> Public computerName As String
'        Dim appID As Short
'        <VBFixedString(50)> Public appVersion As String
'        Dim userID As Integer
'        Dim actionType As Short ' login action = 1, system action= 2, user action = 3, info = 4, succesfull action = 5, warning = 6, error = 7
'        Dim actionObjectID As Short ' 3 = "adm_radiodata"
'        Dim actionFree1ID As Short
'        Dim actionFree2ID As Short
'        Dim actionEventID As Short
'        <VBFixedString(100)> Public actionDescription As String
'        <VBFixedString(300)> Public actionSurrValues As String
'        Dim actionRadio As Short
'        Dim actionContainsID As Byte
'        <VBFixedString(300)> Public actionCommand As String
'    End Structure

'    ' info, warning, error, success audit. failure audit
'    ' event source,
'    ' category,
'    ' place
'    ' eventID
'    ' description
'    ' surr values
'    ' actionCommand


'    ' eventType : user action, info, warning, error
'    ' source    "adm_radiodata"
'    ' category  : sablonok
'    ' object    : sablon varázsló
'    ' itemType : playlist, hanganyag

'    ' eventType: törlés, módosítás

'    Public Sub AppLogSimple(ByVal actionString As String, ByVal callerRadio As Short, Optional ByRef selDescription As String = "")
'        Try
'            If settingsIsLocal = True Then Exit Sub

'            Select Case actionString
'                Case "login_first"
'                    AppLogWrite(1, 1, 1, defAppBuild, "", callerRadio, 0, "")

'                Case "login_successfull"
'                    AppLogWrite(5, 1, 2, "", "", callerRadio, 0, "")


'                Case "login_bad"
'                    AppLogWrite(6, 1, 7, selDescription, "", callerRadio, 0, "")

'                Case "login_cancel"
'                    AppLogWrite(1, 1, 8, "", "", callerRadio, 0, "")

'                Case "app_started"
'                    AppLogWrite(2, 1, 3, "", "", callerRadio, 0, "")
'                    loginCurrentUserNow()

'                Case "login_admin_force_logout"
'                    AppLogWrite(1, 1, 30, selDescription, "", callerRadio, 0, "")

'                Case "app_exit"
'                    AppLogWrite(1, 1, 4, "", "", callerRadio, 0, "")
'                    logOutCurrentUserNow()
'            End Select

'        Catch ex As Exception
'            Call clsComLog.ErrorLogWrite("ERR", "getAppLogPath_Player: " & ex.ToString)
'        End Try
'    End Sub

'    Public Sub AppLogWrite(ByVal selActionType As Short, ByVal selObjectID As Short, ByVal selEventID As Short, ByVal selDescription As String, ByVal selSurrValues As String, ByVal selRadioID As Byte, ByVal selContainsID As Byte, ByVal selCommand As String)

'        Dim file_name As String
'        Dim fnum As Integer
'        Dim fHossz As Integer
'        Dim logSor As appLogItemNew

'        Dim appLogPath As String
'        Dim LastRecord As Integer

'        Try
'            System.Windows.Forms.Application.DoEvents()

'            appLogPath = getAppLogPath(Now, defApplicationName)

'            If DirExists(appLogPath) = False Then
'                If MakeSureDirectoryPathExists(appLogPath) = 0 Then
'                    Call clsComLog.ErrorLogWrite("ERR", "Can't find " & appLogPath)
'                    Exit Sub
'                End If
'            End If

'            file_name = appLogPath & LCase(defApplicationName) & DateTime.Now.ToString("yyMMdd") & ".log"

'            fnum = FreeFile()
'            FileOpen(fnum, file_name, OpenMode.Random, , , Len(logSor))

'            logSor.exactTime = getTheTimeInMS()
'            logSor.computerName = Left(defComputerName, 49)
'            logSor.appID = defApplicationID
'            logSor.appVersion = defAppBuild
'            logSor.userID = currentUserID

'            logSor.actionType = selActionType ' 1=user action, 2=program action, 3=info, 4=warning, 5=error
'            logSor.actionObjectID = selObjectID ' Rádió adatainak szerkesztése
'            logSor.actionEventID = selEventID ' Új hozzáadása
'            logSor.actionFree1ID = 0
'            logSor.actionFree2ID = 0

'            logSor.actionDescription = Left(selDescription, 99)
'            logSor.actionSurrValues = Left(selSurrValues, 290)

'            logSor.actionRadio = selRadioID
'            logSor.actionContainsID = selContainsID
'            logSor.actionCommand = Left(selCommand, 290)

'            fHossz = LOF(fnum) \ Len(logSor)

'            FilePut(fnum, logSor, fHossz + 1)

'            FileClose(fnum)
'            'MessageBox.Show(appLogPath)
'        Catch ex As Exception
'            Call clsComLog.ErrorLogWrite("ERR", "getAppLogPath_Player: " & ex.ToString)
'            FileClose(fnum)
'        End Try

'    End Sub

'    Public Function getAppLogPath(ByVal selDate As Date, ByVal selApplicationName As String) As String
'        Try
'            Return defCommonPath & "log-app\" & LCase(selApplicationName) & "\" & Format(selDate, "yyyy") & "\" & Format(selDate, "MM") & "\" & Format(selDate, "dd") & "\"

'        Catch ex As Exception
'            Call clsComLog.ErrorLogWrite("ERR", "getAppLogPath: " & ex.ToString)
'            Return ""
'        End Try
'    End Function

'    Public Function getAppLogPath_Player(ByVal targetRadio As String, ByVal selDate As Date, ByVal selApplicationName As String) As String
'        Try
'            Return defCommonPath & "log-app\" & LCase(targetRadio) & "\" & LCase(selApplicationName) & "\" & Format(selDate, "yyyy") & "\" & Format(selDate, "MM") & "\" & Format(selDate, "dd") & "\"

'        Catch ex As Exception
'            Call clsComLog.ErrorLogWrite("ERR", "getAppLogPath_Player: " & ex.ToString)
'            Return ""
'        End Try
'    End Function

'	Private Function getLogActionPlaceByID(ByVal appName As String, ByVal actionPlace As Integer) As String
'		On Error GoTo ErrorHandler

'		If actionPlace > 0 Then
'			Select Case appName
'				Case "admintools"
'					getLogActionPlaceByID = permission_task_01_AdminTools(actionPlace)
'				Case "playlisteditor"
'					getLogActionPlaceByID = permission_task_03_PlaylistEditor(actionPlace)
'				Case "surfer"
'					getLogActionPlaceByID = permission_task_04_Surfer(actionPlace)
'				Case "stationcheck"
'					getLogActionPlaceByID = permission_task_05_StationCheck(actionPlace)
'				Case "musicscheduler"
'					getLogActionPlaceByID = permission_task_06_MusicScheduler(actionPlace)
'				Case "newmedia"
'					getLogActionPlaceByID = permission_task_07_NewMedia(actionPlace)
'				Case "commercials"
'					getLogActionPlaceByID = permission_task_08_Commercials(actionPlace)
'				Case "news"
'					getLogActionPlaceByID = permission_task_09_News(actionPlace)
'				Case "simpleclx"
'					getLogActionPlaceByID = permission_task_10_SimpleCLX(actionPlace)
'				Case "reporter"
'					getLogActionPlaceByID = permission_task_11_Reporter(actionPlace)
'			End Select
'		Else
'			getLogActionPlaceByID = permission_task_12_Mam(System.Math.Abs(actionPlace))
'		End If

'		Exit Function
'ErrorHandler: 
'		Call ErrorLogWrite("ERR", "Options getLogActionPlaceByID: " & Err.Number & "  " & Err.Description)
'	End Function

'	Public Sub AppLogReadNew(ByRef grid As AxMSHierarchicalFlexGridLib.AxMSHFlexGrid, ByRef appName As String, ByRef logDate As String, ByRef filter_ComputerName As String, ByRef filter_UserID As Integer)
'		On Error GoTo ErrorHandler

'		Dim file_name As String
'		Dim fnum As Integer
'		Dim where, i As Short
'		Dim logSor As appLogItemNew

'		Dim thisActionType As Short
'		Dim thisComputer As String
'		Dim thisUserID As Integer

'		Dim thisForeColor As Integer

'		Dim canLog As Boolean

'		file_name = getAppLogPath(CDate(logDate), appName) & LCase(appName) & VB6.Format(logDate, "yymmdd") & ".log"


'		If sFileExist(file_name) = False Then
'			Exit Sub
'		End If

'		With grid
'			.Redraw = False

'			where = 1
'			i = 1
'			fnum = FreeFile
'			FileOpen(fnum, file_name, OpenMode.Random, , , Len(logSor))

'			Do While Not EOF(fnum)
'				'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
'				FileGet(fnum, logSor, i)
'				System.Windows.Forms.Application.DoEvents()

'				canLog = True

'				thisActionType = logSor.actionType

'				Select Case thisActionType
'					Case 1
'						' login
'						thisForeColor = &H800000
'					Case 2
'						' system
'						thisForeColor = &HC0C000
'					Case 3
'						' user
'						thisForeColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Black)
'					Case 4
'						' info
'						thisForeColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Blue)
'					Case 5
'						' successfull
'						thisForeColor = &H8000 ' green
'					Case 6
'						' warning
'						thisForeColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red)
'					Case 7
'						' error
'						thisForeColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red)
'					Case Else

'				End Select

'				thisComputer = UCase(Trim(logSor.computerName))
'				thisUserID = logSor.userID

'				If Len(filter_ComputerName) > 0 Then
'					If thisComputer <> filter_ComputerName And thisComputer <> "[" & filter_ComputerName & "]" Then canLog = False
'				End If

'				If filter_UserID > -1 Then
'					If thisUserID <> filter_UserID Then canLog = False
'				End If

'				If canLog = True Then
'					.AddItem("", where)

'					.Row = where
'					.Col = 0
'					.CellAlignment = MSHierarchicalFlexGridLib.AlignmentSettings.flexAlignLeftCenter
'					.set_TextMatrix(where, 0, GetTimeWithMS(logSor.exactTime))

'					.Col = 1
'					.CellAlignment = MSHierarchicalFlexGridLib.AlignmentSettings.flexAlignLeftCenter
'					.CellForeColor = System.Drawing.ColorTranslator.FromOle(thisForeColor)
'					.set_TextMatrix(where, 1, getLogActionPlaceByID(appName, logSor.actionObjectID))

'					.Col = 2
'					.CellAlignment = MSHierarchicalFlexGridLib.AlignmentSettings.flexAlignLeftCenter
'					.CellForeColor = System.Drawing.ColorTranslator.FromOle(thisForeColor)
'					.set_TextMatrix(where, 2, getAvailableElementString(appLogActionEventArray, CInt(logSor.actionEventID)))

'					.Col = 3
'					.CellAlignment = MSHierarchicalFlexGridLib.AlignmentSettings.flexAlignLeftCenter
'					.CellForeColor = System.Drawing.ColorTranslator.FromOle(thisForeColor)
'					.set_TextMatrix(where, 3, Trim(logSor.actionDescription))

'					.Col = 4
'					.CellAlignment = MSHierarchicalFlexGridLib.AlignmentSettings.flexAlignLeftCenter
'					.CellForeColor = System.Drawing.ColorTranslator.FromOle(thisForeColor)
'					Select Case logSor.actionEventID
'						Case 1, 7, 8
'							.set_TextMatrix(where, 4, "")
'						Case Else
'							.set_TextMatrix(where, 4, getThisUser(logSor.userID))
'					End Select

'					.Col = 5
'					.CellAlignment = MSHierarchicalFlexGridLib.AlignmentSettings.flexAlignLeftCenter
'					.CellForeColor = System.Drawing.ColorTranslator.FromOle(thisForeColor)
'					.set_TextMatrix(where, 5, thisComputer)

'					' non visible
'					.set_TextMatrix(where, 6, logSor.actionType)
'					.set_TextMatrix(where, 7, logSor.actionObjectID)

'					.set_TextMatrix(where, 8, logSor.actionSurrValues)
'					.set_TextMatrix(where, 9, logSor.actionCommand)

'					where = where + 1
'				End If

'				i = i + 1
'			Loop 

'			FileClose(fnum)

'			.Redraw = True
'		End With

'		Exit Sub
'ErrorHandler: 
'		grid.Redraw = True
'		FileClose(fnum)
'		Call ErrorLogWrite("ERR", "Options AppLogReadNew: " & Err.Number & "  " & Err.Description & " " & Erl())
'	End Sub
'End Module