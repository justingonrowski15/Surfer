Attribute VB_Name = "modComUsers"
Option Explicit

Public jobNameArray(1 To 12) As String
Public permissionArray(1 To 12) As String

Public userGroupCommandArrayPublic() As String

'*************************************************************************************
'*************************************************************************************
'***
'*************************************************************************************
'*************************************************************************************
Private Type permItem
    userID As Integer
    permission As Integer
End Type

Public Function checkStructureDatabase()
On Error GoTo ErrorHandler
    
    If checkSQLDatabase("structure") = False Then
        Call MsgBox(Replace$(sysCaptions_common_warning(9), "\n", vbNewLine), vbCritical, "42NET")
        End
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("COM - ERR", "checkStructureDatabase: " & Err.Number)
End Function

Public Function checkStructureDatabaseLocal() As Boolean
On Error GoTo ErrorHandler
       
   If DirExists(defCommonPath) = False Or sFileExist2(defCommonSettingsDatabase) = False Then
        Call MsgBox(Replace$(sysCaptions_common_warning(10), "\n", vbNewLine), vbCritical, "42NET")
        checkStructureDatabaseLocal = False
        Exit Function
   End If
   
   checkStructureDatabaseLocal = True

Exit Function
ErrorHandler:
    Call ErrorLogWriteLogin("COM - ERR", "checkStructureDatabaseLocal: " & Err.Number)
End Function

Public Function GetUserAD(selUserLogonName As String, selUserPassword As String) As Integer
On Error GoTo ErrHandler
    
    Dim objRootDSE As IADs
    Dim strDomain As String
    Dim sDomainADsPath As String
    
    Dim conn As New ADODB.Connection
    Dim rs As ADODB.Recordset
    
    ' Get Domain name from RootDSE object.
    Set objRootDSE = GetObject("LDAP://RootDSE")
    strDomain = objRootDSE.Get("DefaultNamingContext")
    
    sDomainADsPath = "LDAP://" & strDomain
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Provider = "ADSDSOObject"
    conn.Properties("ADSI Flag") = ADS_SECURE_AUTHENTICATION
    conn.Properties("User ID") = selUserLogonName
    conn.Properties("Password") = selUserPassword
    'conn.Properties("Encrypt Password") = True
    conn.Open "Active Directory Provider"
    
    Set rs = conn.Execute("SELECT name FROM '" & sDomainADsPath & "' WHERE objectClass='user' AND sAMAccountName='" & selUserLogonName & "'")
     
    If rs.RecordCount > 0 Then
        GetUserAD = 1
    End If
    
    rs.close
    Set rs = Nothing
    
    conn.close
    Set conn = Nothing

Exit Function
ErrHandler:
    Set rs = Nothing
    Set conn = Nothing
    If Err.Number = -2147023541 Then
        ' automation error, means there is no AD server
        GetUserAD = -1
    Else
        Call ErrorLogWriteLogin("COM - ERR", "GetUserAD: " & Err.Description & " " & Err.Number & " " & Erl)
    End If
End Function

Public Function getUserAuthMode(login As String) As Integer
10    On Error GoTo ErrorHandler
          
          Dim rs As ADODB.Recordset
          Dim query As String
          
          Dim groupAuthModeArray() As Long
          
          Dim userGroupCommand As String
          
          Dim i As Long
          Dim thisUserGroupID As Long
          Dim AnswerValue As Integer
          
20        groupAuthModeArray = getAngleArrayLong_Structures("getUserAuthMode", defTblUserGroups, defUserGroupID, defUserGroupAuthMode)
          
30        query = "SELECT * FROM " & defUserTable & " WHERE " & defUserLogin & " = '" & login & "' AND " & defUserCurrent & " = 1"
          
40        Set rs = New ADODB.Recordset
50        rs.CursorLocation = adUseClient
60        rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
          
        
          
70        If rs.RecordCount > 0 Then
80            currentUserID = rs(defUserTableID)
90            currentUser = rs(defUserName)
100           currentLogin = rs(defUserLogin)
110           currentUserRadioOwner = CLng(rs(defUserStation))
              
120           userGroupCommand = "" & rs(defUserUserGroupCommand)
130           userGroupCommandArrayPublic = Split(userGroupCommand, "|")
              
140           If (Not userGroupCommandArrayPublic) = True Then
              
150           Else
160               For i = 0 To UBound(userGroupCommandArrayPublic)
170                   thisUserGroupID = checkLongNumeric(userGroupCommandArrayPublic(i))
                      
180                   If thisUserGroupID > 0 Then
190                       If getAvailableElementLong(groupAuthModeArray, thisUserGroupID) = 1 Then
200                           AnswerValue = 1
210                           Exit For
220                       End If
230                   End If
240               Next i
250           End If
260       Else
270           AnswerValue = -1
280       End If
          
          'AnswerValue = 1 existing user with AD group
          'AnswerValue = 0 existing user with non AD group
          'AnswerValue = -1 non existing user

290       getUserAuthMode = AnswerValue
          
300       rs.close
310       Set rs = Nothing
          
320   Exit Function
ErrorHandler:
330       Set rs = Nothing
340       If Err.Number = -2147023541 Then
              ' automation error, means there is no AD server
350           getUserAuthMode = -1
360       Else
370           Call ErrorLogWriteLogin("COM - ERR", "getUserAuthMode: " & Err.Description & " " & Err.Number & " " & Erl)
380       End If
End Function

Public Function GetUser(login As String, Password As String) As Boolean
10    On Error GoTo ErrorHandler
          
          Dim where As Integer
          Dim query As String
          Dim rs As ADODB.Recordset
          
          Dim cLogin As String
          Dim cPassword As String
          
          Dim AuthModeAnswer As Integer
          Dim AdAnswer As Integer
          
          ' check frm42netdatabase.conSQLStructures
20        If checkSQLDatabase("structure") = False Then
30            Call ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" & vbNewLine & " A rendszer adatbázis nem található!")
40            Set rs = Nothing
50            Exit Function
60        End If
          
70        cLogin = Trim$(login)
80        cPassword = Trim$(Password)
          
          
90        AuthModeAnswer = getUserAuthMode(cLogin)
          'AuthModeAnswer = 1 existing user with AD group
          'AuthModeAnswer = 0 existing user with non AD group
          'AuthModeAnswer = -1 non existing user
          
          'Debug.Print "AuthModeAnswer: " & AuthModeAnswer
          
100       If AuthModeAnswer = 1 Then
              ' user found in local database
              
110           AdAnswer = GetUserAD(cLogin, cPassword)
              
120           If AdAnswer = 1 Then
                  ' user found
130               Set rs = Nothing
140               GetUser = True
150               Exit Function
160           ElseIf AdAnswer = 0 Then
                  ' exitsing AD server, but user not found
170               Set rs = Nothing
180               GetUser = False
190               Exit Function
200           End If
              
210       ElseIf AuthModeAnswer = -1 Then
              ' user not found in local database
220           Set rs = Nothing
230           GetUser = False
240           Exit Function
250       End If
           
          ' if AdAnswer = -1 continue with local query
          
          'ErrorLogWrite "", "load 1: " & cPassword
          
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
          
          'ErrorLogWrite "", "load 2: " & cPassword
          
          'format(var, "@@@@@@")
                
          'Debug.Print "cPassword: " & cPassword
          
          'Debug.Print "EncryptText: " & EncryptText(cPassword, "password")
          
          'ErrorLogWrite "", "load 3: " & EncryptText(cPassword, "password")
         
          'Debug.Print "42NET"
260       query = "SELECT * FROM " & defUserTable & " WHERE " & _
                  defUserLogin & " = '" & cLogin & "'" & _
                  " AND " & defUserPassword & " = '" & EncryptText(cPassword, "password") & "'" & _
                  " AND " & defUserCurrent & " = 1"
          
          
270       Set rs = New ADODB.Recordset
280       rs.CursorLocation = adUseClient
290       rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
          
          
300       If rs.RecordCount > 0 Then
310           GetUser = True
320       Else
330           GetUser = False
340       End If
              
350       rs.close
360       Set rs = Nothing
          
370   Exit Function
ErrorHandler:
380       Call ErrorLogWrite("ERR", "GetUser: " & Err.Description & " " & Erl)
390       Set rs = Nothing
400       CloseConnection "structure", False
End Function

Public Function GetUserInAutoMode(selRadioID As Integer) As Boolean
10    On Error GoTo ErrorHandler
          
          Dim where As Integer
          Dim query As String
          Dim rs As ADODB.Recordset
          
          Dim cLogin As String
          
          ' check frm42netdatabase.conSQLStructures
20        If checkSQLDatabase("structure") = False Then
30            Call ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" & vbNewLine & " A rendszer adatbázis nem található!")
40            Set rs = Nothing
50            Exit Function
60        End If
          
70        cLogin = Trim$(defAutoLogin)
          
80        query = "SELECT * FROM " & defUserTable & " WHERE " & _
                  defUserLogin & " = '" & cLogin & "'" & _
                  " AND " & defUserCurrent & " = 1"
          
90        Set rs = New ADODB.Recordset
100       rs.CursorLocation = adUseClient
110       rs.Open query, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
           
120       If rs.RecordCount > 0 Then
130           GetUserInAutoMode = True
140           currentUserID = rs(defUserTableID)
150           currentUser = rs(defUserName)
160           currentLogin = rs(defUserLogin)
170           currentUserRadioOwner = selRadioID 'CLng(rs(defUserStation))
180       Else
190           GetUserInAutoMode = False
              
200           currentUserID = 0
210           currentUser = "AUTO"
220           currentLogin = "AUTO"
230           currentUserRadioOwner = selRadioID
240       End If
              
250       rs.close
260       Set rs = Nothing
          
270   Exit Function
ErrorHandler:
280       Call ErrorLogWrite("ERR", "GetUserInAutoMode: " & Err.Description & " " & Erl)
290       Set rs = Nothing
300       CloseConnection "structure", False
End Function

Public Sub loginCurrentUserNow()
On Error GoTo ErrorHandler

  '!!! Err.desctiption
    
    Dim rs As ADODB.Recordset
    
    ' check frm42netdatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Call ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" & vbNewLine & " A rendszer adatbázis nem található!")
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open defTblCurrentLogins, frm42NETDatabase.conSQLStructures, adOpenKeyset, adLockOptimistic, adCmdTable
    rs.AddNew
    
    rs(defCurrentLoginTime) = NormalToUnix(Now, "loginCurrentUserNow")
    rs(defCurrentLoginUserID) = currentUserID
    rs(defCurrentLoginAppID) = defApplicationID
    rs(defCurrentLoginComputer) = setDatabaseTextFieldNews(Environ("ComputerName"), 99)
    rs(defCurrentLoginIP) = setDatabaseTextFieldNews(getFirstIPAddressFromHost, 20)
    rs(defCurrentLoginPort) = Left$(currentLoginServerPort, 4)
    rs(defCurrentLoginEnvUserName) = setDatabaseTextFieldNews(Environ("UserName"), 39)
    rs(defCurrentLoginEnvDomain) = setDatabaseTextFieldNews(Environ("UserDomain"), 39)
    rs(defCurrentLoginEnvElse1) = ""
    rs(defCurrentLoginEnvElse2) = ""
    rs(defCurrentLoginLastActionTime) = NormalToUnix(Now, "loginCurrentUserNow")
    rs(defCurrentLoginLastActionDescription) = ""
    rs(defCurrentLoginStatus) = 0
    rs(defCurrentLoginAdminAction) = 0
    
    rs.Update
    
    currentLoginSessionID = rs(defCurrentLoginsTableID)
    
    rs.close
    Set rs = Nothing
 
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "loginCurrentUserNow: " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

Public Sub logOutCurrentUserNow()
On Error GoTo ErrorHandler
    
    executeQuery_SQL "structure", "DELETE FROM " & defTblCurrentLogins & " WHERE " & defCurrentLoginsTableID & " = " & currentLoginSessionID
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "logOutCurrentUserNow: " & Err.Description & " " & Erl)
End Sub

Public Sub requestLogoutFromAdmin(ByVal logoutData As String)
On Error GoTo ErrorHandler
    
    AppLogSimple "login_admin_force_logout", 0, logoutData
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "requestLogoutFromAdmin: " & Err.Description & " " & Erl)
End Sub


Public Sub setPermissionArray()
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long
    Dim permSor As permItem
    Dim where As Long
    
    Dim selUserID As Long
    Dim selJobID As Long
    
    file_name = defCommonDataPath & "permissions" & ".per"
    If sFileExist(file_name) = False Then createPermissionArrayFileOfNotExists
     
    fnum = FreeFile
    
    Erase permissionArray
    
    Open file_name For Random As #fnum Len = Len(permSor)
    
    DoEvents
    Do While Not EOF(fnum)
        DoEvents
        where = where + 1
        Get #fnum, where, permSor
        
        selJobID = permSor.permission
        
        ' only valid lines
        If selJobID > 0 Then
            permissionArray(selJobID) = permissionArray(selJobID) & "|" & permSor.userID
        End If
    Loop
    Close #fnum

Exit Sub
ErrorHandler:
    Close #fnum
    Call ErrorLogWrite("ERR", "readPermissions: " & Err.Description & " " & Erl)
End Sub

Public Sub createPermissionArrayFileOfNotExists()
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long
    Dim permSor As permItem
    Dim where As Long
    
    Dim appID As Integer
    
    file_name = defCommonDataPath & "permissions" & ".per"
    
    fnum = FreeFile
    Open file_name For Random As fnum Len = Len(permSor)
    
    Do While Not EOF(fnum)
        where = where + 1
        Get #fnum, where, permSor
    Loop
    
    For appID = 1 To 12
        where = where + 1
        permSor.userID = 1
        permSor.permission = appID
        Put #fnum, where, permSor
    Next appID
    
    Close #fnum
    
Exit Sub
ErrorHandler:
    Close #fnum
    Call ErrorLogWrite("ERR", "createPermissionArrayFileOfNotExists: " & Err.Description & " " & Erl)
End Sub

Public Function readThisPermission(userID As Long, jobID As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim permCommand As String
    Dim permArray() As String
    Dim i As Long
    Dim selUserID As Long
    
    permCommand = getAvailableElementString(permissionArray, CLng(jobID))
    
    permArray = Split(permCommand, "|")
    
    If (Not permArray) = True Then
    
    Else
        For i = 0 To UBound(permArray)
            selUserID = checkLongNumeric(permArray(i))
            'Debug.Print "" & selUserID & " " & userID
            If selUserID = userID Then
                readThisPermission = 1
                Exit Function
            End If
        Next i
    End If
     
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "readThisPermission: " & Err.Number)
End Function

'*************************************************************************************
'*************************************************************************************
'***
'*************************************************************************************
'*************************************************************************************
Public Sub SetJobs()
On Error GoTo ErrorHandler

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
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SetJobs: " & Err.Number)
End Sub

Public Function getThisJobID(jobName As String)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim jobFound As Boolean
    
    For i = 1 To 12
        If jobNameArray(i) = jobName Then
            jobFound = True
            Exit For
        End If
    Next i
    
    If jobFound = True Then getThisJobID = i
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisJobID: " & Err.Number)
End Function
