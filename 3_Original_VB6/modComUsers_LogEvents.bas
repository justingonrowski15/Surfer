Attribute VB_Name = "modComUsers_LogEvents"
Option Explicit

Private Type appLogItemNew
    exactTime As Long
    computerName As String * 50
    appID As Integer
    appVersion As String * 18
    userID As Long
    
    actionType As Integer ' login action = 1, system action= 2, user action = 3, info = 4, succesfull action = 5, warning = 6, error = 7
    
    actionObjectID As Integer  ' 3 = "adm_radiodata"
    actionFree1ID As Integer
    actionFree2ID As Integer
    
    actionEventID As Integer
    
    actionDescription As String * 100
    actionSurrValues As String * 300
    actionRadio As Integer
    actionContainsID As Byte
    actionCommand As String * 300
End Type

' info, warning, error, success audit. failure audit
' event source,
' category,
' place
' eventID
' description
' surr values
' actionCommand


' eventType : user action, info, warning, error
' source    "adm_radiodata"
' category  : sablonok
' object    : sablon varázsló
' itemType : playlist, hanganyag

' eventType: törlés, módosítás

Public Sub AppLogSimple(ByVal actionString As String, ByVal callerRadio As Integer, Optional selDescription As String)
On Error GoTo ErrorHandler

    If settingsIsLocal = True Then Exit Sub

    Select Case actionString
        Case "login_first"
            AppLogWrite 1, 1, 1, defAppBuild, "", callerRadio, 0, ""

        Case "login_successfull"
            AppLogWrite 5, 1, 2, "", "", callerRadio, 0, ""


        Case "login_bad"
            AppLogWrite 6, 1, 7, selDescription, "", callerRadio, 0, ""

        Case "login_cancel"
            AppLogWrite 1, 1, 8, "", "", callerRadio, 0, ""

        Case "app_started"
            AppLogWrite 2, 1, 3, "", "", callerRadio, 0, ""
            loginCurrentUserNow

        Case "login_admin_force_logout"
            AppLogWrite 1, 1, 30, selDescription, "", callerRadio, 0, ""

        Case "app_exit"
            AppLogWrite 1, 1, 4, "", "", callerRadio, 0, ""
            logOutCurrentUserNow
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "AppLogSimple: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub AppLogWrite(ByVal selActionType As Integer, _
                      ByVal selObjectID As Integer, _
                      ByVal selEventID As Integer, _
                      ByVal selDescription As String, _
                      ByVal selSurrValues As String, _
                      ByVal selRadioID As Byte, _
                      ByVal selContainsID As Byte, _
                      ByVal selCommand As String)

On Error GoTo ErrorHandler

    Dim file_name As String
    Dim fnum As Long
    Dim fHossz As Long
    Dim logSor As appLogItemNew
    
    Dim appLogPath As String
    
    DoEvents
    
    appLogPath = getAppLogPath(Now, defApplicationName)
    
    If DirExists(appLogPath) = False Then
        If MakeSureDirectoryPathExists(appLogPath) = 0 Then
            Call ErrorLogWrite("ERR", "Can't find log path " & appLogPath)
            Exit Sub
        End If
    End If
    
    file_name = appLogPath & LCase(defApplicationName) & Format(Date, "yyMMdd") & ".log"
    
    fnum = FreeFile
    Open file_name For Random As #fnum Len = Len(logSor)
    
    logSor.exactTime = getTheTimeInMS
    logSor.computerName = Left$(defComputerName, 49)
    logSor.appID = defApplicationID
    logSor.appVersion = defAppBuild
    logSor.userID = currentUserID
    
    logSor.actionType = selActionType       ' 1=user action, 2=program action, 3=info, 4=warning, 5=error
    logSor.actionObjectID = selObjectID  ' Rádió adatainak szerkesztése
    logSor.actionEventID = selEventID ' Új hozzáadása
    logSor.actionFree1ID = 0
    logSor.actionFree2ID = 0
    
    logSor.actionDescription = Left$(selDescription, 99)
    logSor.actionSurrValues = Left$(selSurrValues, 290)
    
    logSor.actionRadio = selRadioID
    logSor.actionContainsID = selContainsID
    logSor.actionCommand = Left$(selCommand, 290)
    
    fHossz = LOF(fnum) \ Len(logSor)

    Put #fnum, fHossz + 1, logSor

    Close #fnum
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Close #fnum
    Resume ExitFromSub
End Sub

Public Function getAppLogPath(ByVal selDate As Date, ByVal selApplicationName As String) As String
On Error GoTo ErrorHandler
    
    getAppLogPath = defCommonPath & "log-app\" & LCase(selApplicationName) & "\" & Format(selDate, "yyyy") & "\" & Format(selDate, "MM") & "\" & Format(selDate, "dd") & "\"
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAppLogPath: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function getAppLogPath_Player(ByVal targetRadio As String, ByVal selDate As Date, ByVal selApplicationName As String) As String
On Error GoTo ErrorHandler
    
    getAppLogPath_Player = defCommonPath & "log-app\" & LCase(targetRadio) & "\" & LCase(selApplicationName) & "\" & Format(selDate, "yyyy") & "\" & Format(selDate, "MM") & "\" & Format(selDate, "dd") & "\"
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getAppLogPath_Player: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Private Function getLogActionPlaceByID(ByVal appName As String, ByVal actionPlace As Long) As String
On Error GoTo ErrorHandler
    
    If actionPlace > 0 Then
        Select Case appName
            Case "admintools"
                getLogActionPlaceByID = permission_task_01_AdminTools(actionPlace)
            Case "playlisteditor"
                getLogActionPlaceByID = permission_task_03_PlaylistEditor(actionPlace)
            Case "surfer"
                getLogActionPlaceByID = permission_task_04_Surfer(actionPlace)
            Case "stationcheck"
                getLogActionPlaceByID = permission_task_05_StationCheck(actionPlace)
            Case "musicscheduler"
                getLogActionPlaceByID = permission_task_06_MusicScheduler(actionPlace)
            Case "newmedia"
                getLogActionPlaceByID = permission_task_07_NewMedia(actionPlace)
            Case "commercials"
                getLogActionPlaceByID = permission_task_08_Commercials(actionPlace)
            Case "news"
                getLogActionPlaceByID = permission_task_09_News(actionPlace)
            Case "simpleclx"
                getLogActionPlaceByID = permission_task_10_SimpleCLX(actionPlace)
            Case "reporter"
                getLogActionPlaceByID = permission_task_11_Reporter(actionPlace)
        End Select
    Else
        getLogActionPlaceByID = permission_task_12_Mam(Abs(actionPlace))
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options getLogActionPlaceByID: " & Err.Number & "  " & Err.Description)
End Function

Public Sub AppLogReadNew(grid As MSHFlexGrid, _
                     appName As String, _
                     logDate As String, _
                     filter_ComputerName As String, _
                     filter_UserID As Long)
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long
    Dim where As Integer, i As Integer
    Dim logSor As appLogItemNew
    
    Dim thisActionType As Integer
    Dim thisComputer As String
    Dim thisUserID As Long
    
    Dim thisForeColor As Long
    
    Dim canLog As Boolean
    
    file_name = getAppLogPath(logDate, appName) & LCase(appName) & Format(logDate, "yyMMdd") & ".log"
    
    'Debug.Print file_name
     
    If sFileExist(file_name) = False Then
        Exit Sub
    End If
        
    With grid
        .Redraw = False
        
        where = 1
        i = 1
        fnum = FreeFile
        Open file_name For Random As #fnum Len = Len(logSor)
        
        Do While Not EOF(fnum)
            Get #fnum, i, logSor
            DoEvents
            
            canLog = True
            
            thisActionType = logSor.actionType
            
            Select Case thisActionType
                Case 1
                    ' login
                    thisForeColor = &H800000
                Case 2
                    ' system
                    thisForeColor = &HC0C000
                Case 3
                    ' user
                    thisForeColor = vbBlack
                Case 4
                    ' info
                    thisForeColor = vbBlue
                Case 5
                    ' successfull
                    thisForeColor = &H8000& ' green
                Case 6
                    ' warning
                    thisForeColor = vbRed
                Case 7
                    ' error
                    thisForeColor = vbRed
                Case Else
                
            End Select
            
            thisComputer = UCase(Trim(logSor.computerName))
            thisUserID = logSor.userID
            
            If Len(filter_ComputerName) > 0 Then
                If thisComputer <> filter_ComputerName And _
                    thisComputer <> "[" & filter_ComputerName & "]" Then canLog = False
            End If
            
            If filter_UserID > -1 Then
                If thisUserID <> filter_UserID Then canLog = False
            End If
            
            If canLog = True Then
                .AddItem "", where
                
                .Row = where
                .Col = 0
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(where, 0) = GetTimeWithMS(logSor.exactTime)
                
                .Col = 1
                .CellAlignment = flexAlignLeftCenter
                .CellForeColor = thisForeColor
                .TextMatrix(where, 1) = getLogActionPlaceByID(appName, logSor.actionObjectID)
                
                .Col = 2
                .CellAlignment = flexAlignLeftCenter
                .CellForeColor = thisForeColor
                .TextMatrix(where, 2) = getAvailableElementString(appLogActionEventArray, CLng(logSor.actionEventID))
                
                .Col = 3
                .CellAlignment = flexAlignLeftCenter
                .CellForeColor = thisForeColor
                .TextMatrix(where, 3) = Trim(logSor.actionDescription)
                
                .Col = 4
                .CellAlignment = flexAlignLeftCenter
                .CellForeColor = thisForeColor
                'Debug.Print logSor.actionEventID
                Select Case logSor.actionEventID
                    Case 1, 7, 8
                        .TextMatrix(where, 4) = ""
                    Case Else
                        .TextMatrix(where, 4) = getThisUser(logSor.userID)
                End Select
               
                .Col = 5
                .CellAlignment = flexAlignLeftCenter
                .CellForeColor = thisForeColor
                .TextMatrix(where, 5) = thisComputer
                
                ' non visible
                .TextMatrix(where, 6) = logSor.actionType
                .TextMatrix(where, 7) = logSor.actionObjectID
                
                .TextMatrix(where, 8) = logSor.actionSurrValues
                .TextMatrix(where, 9) = logSor.actionCommand
                
                where = where + 1
            End If
            
            i = i + 1
        Loop
        
        Close #fnum
        
        .Redraw = True
    End With

Exit Sub
ErrorHandler:
    grid.Redraw = True
    Close #fnum
    Call ErrorLogWrite("ERR", "Options AppLogReadNew: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub
