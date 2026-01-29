Option Strict Off
Option Explicit On

Module modComUsers_LogEvents
    Private Structure appLogItemNew
        Dim exactTime As Integer
        <VBFixedString(50), System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValArray, SizeConst:=50)> Public computerName() As Char
        Dim appID As Short
        <VBFixedString(18), System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValArray, SizeConst:=18)> Public appVersion() As Char
        Dim userID As Integer
        Dim actionType As Short ' login action = 1, system action= 2, user action = 3, info = 4, succesfull action = 5, warning = 6, error = 7
        Dim actionObjectID As Short ' 3 = "adm_radiodata"
        Dim actionFree1ID As Short
        Dim actionFree2ID As Short
        Dim actionEventID As Short
        <VBFixedString(100), System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValArray, SizeConst:=100)> Public actionDescription() As Char
        <VBFixedString(300), System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValArray, SizeConst:=300)> Public actionSurrValues() As Char
        Dim actionRadio As Short
        Dim actionContainsID As Byte
        <VBFixedString(300), System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValArray, SizeConst:=300)> Public actionCommand() As Char
    End Structure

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

    Public Sub AppLogSimple(ByVal actionString As String, ByVal callerRadio As Short, Optional ByRef selDescription As String = "")

        If settingsIsLocal = True Then Exit Sub

        Try

            Select Case actionString
                Case "login_first"
                    AppLogWrite(1, 1, 1, defAppBuild, "", callerRadio, 0, "")

                Case "login_successfull"
                    AppLogWrite(5, 1, 2, "", "", callerRadio, 0, "")


                Case "login_bad"
                    AppLogWrite(6, 1, 7, selDescription, "", callerRadio, 0, "")

                Case "login_cancel"
                    AppLogWrite(1, 1, 8, "", "", callerRadio, 0, "")

                Case "app_started"
                    AppLogWrite(2, 1, 3, "", "", callerRadio, 0, "")
                    loginCurrentUserNow()

                Case "login_admin_force_logout"
                    AppLogWrite(1, 1, 30, selDescription, "", callerRadio, 0, "")

                Case "app_exit"
                    AppLogWrite(1, 1, 4, "", "", callerRadio, 0, "")
                    logOutCurrentUserNow()
            End Select

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "AppLogSimple: " & ex.tostring)
        End Try

    End Sub

    Public Sub AppLogWrite(ByVal selActionType As Short, ByVal selObjectID As Short, ByVal selEventID As Short, ByVal selDescription As String, ByVal selSurrValues As String, ByVal selRadioID As Byte, ByVal selContainsID As Byte, ByVal selCommand As String)
        Dim file_name As String
        Dim fnum As Integer
        Dim fHossz As Integer
        Dim logSor As appLogItemNew

        Dim appLogPath As String


        Exit Sub

        'DoEvents()

        Try
            appLogPath = getAppLogPath(Now, defApplicationName)

            If IO.Directory.Exists(appLogPath) = False Then
                If MakeSureDirectoryPathExists(appLogPath) = 0 Then
                    Call clsComLog.ErrorLogWrite("ERR", "Can't find " & appLogPath)
                    Exit Sub
                End If
            End If

            file_name = appLogPath & LCase(defApplicationName) & Format(Today, "yymmdd") & ".log"

            fnum = FreeFile()
            FileOpen(fnum, file_name, OpenMode.Random, , , Len(logSor))

            logSor.exactTime = getTheTimeInMS
            logSor.computerName = Left(defComputerName, 49)
            logSor.appID = defApplicationID
            logSor.appVersion = defAppBuild
            logSor.userID = currentUserID

            logSor.actionType = selActionType ' 1=user action, 2=program action, 3=info, 4=warning, 5=error
            logSor.actionObjectID = selObjectID ' Rádió adatainak szerkesztése
            logSor.actionEventID = selEventID ' Új hozzáadása
            logSor.actionFree1ID = 0
            logSor.actionFree2ID = 0

            logSor.actionDescription = Left(selDescription, 99)
            logSor.actionSurrValues = Left(selSurrValues, 290)

            logSor.actionRadio = selRadioID
            logSor.actionContainsID = selContainsID
            logSor.actionCommand = Left(selCommand, 290)

            fHossz = LOF(fnum) \ Len(logSor)

            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(fnum, logSor, fHossz + 1)

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "AppLogWrite: " & ex.tostring)
        Finally
            FileClose(fnum)
        End Try
    End Sub

    Public Function getAppLogPath(ByVal selDate As Date, ByVal selApplicationName As String) As String
        Dim appLogPath As String

        Try
            appLogPath = defCommonPath & "log-app\" & LCase(selApplicationName) & "\" & Format(selDate, "yyyy") & "\" & Format(selDate, "MM") & "\" & Format(selDate, "dd") & "\"
            Return appLogPath
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "getAppLogPath: " & ex.ToString)
            Return ""
        End Try
    End Function
End Module