Imports System
Imports System.IO

Imports _42NET.Common


Public Class clsComLog
    Implements IDisposable
    Public Enum LogLevel
        InfoLevel
        WarningLevel
        ErrorLevel
        ExtendedLevel
    End Enum

    Public Shared strDefaultErrorLogPath As String = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData)
    Public Shared strAppShortName As String = ""

    Public Shared lstLogEvents As New ObjectModel.ObservableCollection(Of PROPERTY_LOG)
    Public Shared lstSettingsEvents As New ObjectModel.ObservableCollection(Of PROPERTY_SETTINGS)

    Public Shared boolIsIde As Boolean
    Public Shared boolIsChecked As Boolean

    Public Shared boolJustFlushLogAndSettings As Boolean
    Public Shared intAutoDeleteLogsInterval As Integer
    Public Shared strAutoDeleteState As String = "AutoDelete: OK!"
    Public Shared strSettingsState As String

    Private tmrLog As System.Threading.Timer
    Private tmrAutoDeleteAndAutoMove As System.Threading.Timer
    Private tmrSettings As System.Threading.Timer

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.15. 18:42
    ''' purpose: Initializes a new instance of the <see cref="clsComLog"/> class.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    Public Sub New()
        Try
            Dim cbLog As New System.Threading.TimerCallback(AddressOf tmrLog_Tick)
            tmrLog = New System.Threading.Timer(cbLog, Nothing, 0, 1)

            Dim cbAutoDeleteAndAutoMove As New System.Threading.TimerCallback(AddressOf tmrAutoDeleteAndAutoMove_Tick)
            tmrAutoDeleteAndAutoMove = New System.Threading.Timer(cbAutoDeleteAndAutoMove, Nothing, 0, 1000)

            Dim cbSettings As New System.Threading.TimerCallback(AddressOf tmrSettings_Tick)
            tmrSettings = New System.Threading.Timer(cbSettings, Nothing, 0, 1)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("clsComLog().New", "Exception", ex)
        End Try
    End Sub

    Private objPreviousLogEvent As PROPERTY_LOG
    Private intTryToSaveLogCounter As Integer = 0
    Private intTryToSaveLogCount As Integer = 3
    Private ReadOnly objLockLog As New Object()

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.13. 14:23
    ''' purpose: Logging in another thread.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="objState">The object of the event.</param>
    Public Sub tmrLog_Tick(ByVal objState As Object)
        Dim dtStartTime As DateTime = DateTime.Now

        If Not System.Threading.Monitor.TryEnter(objLockLog) Then
            Exit Sub
        End If

        Try
            If clsComLog.lstLogEvents.Count > 0 Then
                'tbLogState.Dispatch(Sub(p) p.Text = "Log state: " & clsComLog.lstLogEvents.Count)
                Dim intIndexToDelete = 0
                Dim objLogEvent As New PROPERTY_LOG()
                Dim strFile As String = ""
                Try
                    objLogEvent = clsComLog.lstLogEvents.ElementAt(intIndexToDelete)
                    If objLogEvent IsNot Nothing Then
                        If objLogEvent.LogFile IsNot Nothing Then
                            If System.IO.Path.GetDirectoryName(Trim(objLogEvent.LogFile)) <> "" Then
                                strFile = objLogEvent.LogFile
                            End If
                        End If

                        If strFile = "" Then
                            strFile = clsComLog.strDefaultErrorLogPath & "\42NET\error\" & clsComLog.strAppShortName & "\" & "error-" & clsComLog.strAppShortName & "-invalidlog-" & DateTime.Now.ToString("yyyyMMdd") & ".log"
                        End If

                        If Not System.IO.Directory.Exists(System.IO.Path.GetDirectoryName(strFile)) Then
                            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(strFile))
                        End If

                        Dim boolLogAppend As Boolean = True
                        If Not IsNothing(objLogEvent.LogAppend) Then
                            boolLogAppend = objLogEvent.LogAppend
                        End If

                        If Not GetFileIsReadOnly(strFile) Then
                            SetFileLockState(strFile, True)
                            Using swFile = New IO.StreamWriter(strFile, boolLogAppend)
                                If Not boolJustFlushLogAndSettings Then
                                    If objLogEvent.LogString IsNot Nothing Then
                                        swFile.WriteLine(objLogEvent.LogString)
                                        Debug.WriteLine("CONSOLE: " & objLogEvent.LogString)
                                    Else
                                        clsComLog.ErrorLogWrite("tmrLog", "Invalid LogEvent: " & strFile)
                                    End If
                                End If
                            End Using
                        Else
                            Exit Try
                        End If
                    End If

                    clsComLog.lstLogEvents.Remove(objLogEvent)
                    'clsComLog.LW("Elapsed time for write into file: " & ((DateTime.Now - dtStartTime).TotalMilliseconds / 1000))
                Catch ex As IO.IOException
                    Debug.WriteLine("tmrLog: Log save problem: " & ex.ToString())
                Catch ex As Exception
                    If objLogEvent.Equals(objPreviousLogEvent) Then
                        intTryToSaveLogCount = +1

                        If intTryToSaveLogCount > intTryToSaveLogCount Then
                            clsComLog.lstLogEvents.Remove(objLogEvent)
                            objPreviousLogEvent = Nothing
                        End If
                    End If
                    Debug.WriteLine("tmrLog: Collection problem: " & ex.ToString())
                Finally
                    SetFileLockState(strFile, False)
                End Try
            End If

            If clsComLog.boolJustFlushLogAndSettings Then
                tmrAutoDeleteAndAutoMove_Tick(Nothing)
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("clsComLog().tmrLog_Tick", ex.ToString)
        Finally
            ExitLock(objLockLog)
        End Try
    End Sub

    Private ReadOnly objLockAutoDeleteAndAutoMove As New Object()

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.15. 16:42
    ''' purpose: Automatic delete and automatic move in another thread.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="objState">State of the object.</param>
    Public Sub tmrAutoDeleteAndAutoMove_Tick(ByVal objState As Object)
        If Not System.Threading.Monitor.TryEnter(objLockAutoDeleteAndAutoMove) Then
            Exit Sub
        End If

        Try
            If clsComLog.lstLogEvents.Count = 0 And defLogPath IsNot Nothing Then
                If System.IO.Directory.Exists(clsComLog.strDefaultErrorLogPath & "\42NET\error\") Then
                    Dim strFiles() As String = System.IO.Directory.GetFiles(clsComLog.strDefaultErrorLogPath & "\42NET\error\", "*.*", IO.SearchOption.TopDirectoryOnly)

                    For Each strFile In strFiles
                        Dim strMoveToDirectory As String = System.IO.Path.GetDirectoryName(defLogPath.Replace("\log", "\log-app") & "\" & clsComLog.strAppShortName & "\" & Environment.MachineName.ToLower() & "\") & "\"
                        Dim strMoveFileTo As String = strMoveToDirectory & System.IO.Path.GetFileName(strFile)

                        If Not System.IO.Directory.Exists(strMoveToDirectory) Then
                            Try
                                System.IO.Directory.CreateDirectory(strMoveToDirectory)
                            Catch ex As Exception
                                Continue For
                            End Try
                        End If

                        If Not System.IO.Path.GetFileNameWithoutExtension(strFile).EndsWith(DateTime.Now.ToString("yyMMdd")) Then
                            If GetFileIsReadOnly(strFile) Or GetFileIsReadOnly(strMoveFileTo) Then
                                Continue For
                            End If
                        End If

                        While Not System.Threading.Monitor.TryEnter(objLockLog)
                            DoEvents()
                        End While

                        SetFileLockState(strFile, True)
                        SetFileLockState(strMoveFileTo, True)

                        Try
                            If System.IO.File.Exists(strMoveFileTo) Then
                                WriteEventLog(-1, -1, "Add lines from log file to another what already have content: " & strFile & " > " & strMoveFileTo, True, False)
                                Using srFile As New System.IO.StreamReader(strFile)
                                    Using swFile As New System.IO.StreamWriter(strMoveFileTo, True)
                                        While srFile.Peek <> -1
                                            swFile.WriteLine(srFile.ReadLine())
                                        End While
                                    End Using
                                End Using
                            Else
                                WriteEventLog(-1, -1, "Copy log file to common log path: " & strFile & " > " & strMoveFileTo, False, False)
                                System.IO.File.Copy(strFile, strMoveFileTo)
                            End If

                            WriteEventLog(-1, -1, "Delete old log file from local path: " & strFile, True, False)
                            DeleteFile(-1, strFile)
                        Catch ex As Exception
                            clsComLog.ErrorLogWrite("MainWindow().tmrAutoDeleteAndAutoMove.CopyOrMerge", ex.ToString)
                        Finally
                            SetFileLockState(strFile, False)
                            SetFileLockState(strMoveFileTo, False)
                            ExitLock(objLockLog)
                        End Try
                    Next
                End If

                If intAutoDeleteLogsInterval > 0 Then
                    Dim dtAutoDeleteFromDate As DateTime = DateTime.Now.AddDays(0 - intAutoDeleteLogsInterval)

                    WriteEventLog(-1, -1, "Delete old log files which is older then " & dtAutoDeleteFromDate, True, False)

                    AutoDeleteFilesInInterval(-1, "event", System.IO.Path.GetDirectoryName(defLogPath.Replace("\log", "\log-app") & "\" & defApplicationName & "\" & Environment.MachineName.ToLower() & "\"), "event-" & clsComLog.strAppShortName & "-", dtAutoDeleteFromDate, "yyMMdd", Nothing, strAutoDeleteState)
                    AutoDeleteFilesInInterval(-1, "error", System.IO.Path.GetDirectoryName(defLogPath.Replace("\log", "\log-app") & "\" & defApplicationName & "\" & Environment.MachineName.ToLower() & "\"), "error-" & clsComLog.strAppShortName & "-", dtAutoDeleteFromDate, "yyMMdd", Nothing, strAutoDeleteState)
                End If
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("clsComLog().tmrAutoDeleteAndAutoMove", ex.ToString)
        Finally
            ExitLock(objLockAutoDeleteAndAutoMove)
        End Try
    End Sub

    Private ReadOnly objLockSettings As New Object()

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.13. 14:23
    ''' purpose: Save settings to file.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="objState">The object of the event.</param>
    Private Sub tmrSettings_Tick(ByVal objState As Object)
        If Not System.Threading.Monitor.TryEnter(objLockSettings) Then
            Exit Sub
        End If

        Dim dtStartTime As DateTime = DateTime.Now

        Try
            If clsComLog.lstSettingsEvents.Count > 0 Then
                Dim objSettingsEvent = clsComLog.lstSettingsEvents.ElementAt(0)
                If Not clsComLog.boolJustFlushLogAndSettings Then
                    'clsComLog.LW("Save settings to Filename: " & objSettingsEvent.INIFile & " - Section: " & objSettingsEvent.INISection & " - Key: " & objSettingsEvent.INIKey & " - Value: " & objSettingsEvent.INIValue)
                End If
                clsComIni.sWriteINIPath(objSettingsEvent.INISection, objSettingsEvent.INIKey, objSettingsEvent.INIValue, objSettingsEvent.INIFile)
                clsComLog.lstSettingsEvents.Remove(objSettingsEvent)
                'clsComLog.LW("Elapsed time for save settings into file: " & ((DateTime.Now - dtStartTime).TotalMilliseconds / 1000))
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("clsComLog().tmrSettings_Tick", ex.ToString)
        Finally
            ExitLock(objLockSettings)
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 12:01
    ''' purpose: Handler for events, write, send to error log and show a MessageBox, if it's needed.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="strWhoSaid">The string who said.</param>
    ''' <param name="strString">The string string.</param>
    ''' <param name="boolToMessageBox">if set to <c>true</c> [bool to message box].</param>
    ''' <param name="boolToLog">if set to <c>true</c> [bool to log].</param>
    ''' <param name="boolToErrorLog">if set to <c>true</c> [bool to error log].</param>
    ''' <param name="strOwnFileName">Name of the string own file.</param>
    ' TODO: remove this function there are 457 references :)
    Public Shared Sub CW(ByVal strWhoSaid As String,
                         ByVal strString As String,
                         ByVal boolToMessageBox As Boolean,
                         ByVal boolToLog As Boolean,
                         ByVal boolToErrorLog As Boolean,
                         Optional ByVal strOwnFileName As String = Nothing)
        Try
            If boolToMessageBox Then
                Dim l_msgBox As New frmMsgBox(My.Application.Info.Title, strString)
                l_msgBox.ShowDialog()
            End If

            If boolToErrorLog Then
                clsComLog.ErrorLogWrite(strWhoSaid, strString)
            Else
                clsComLog.ApplicationLogWrite(LogLevel.InfoLevel, strWhoSaid, strString)
            End If

        Catch ex As Exception
            Debug.WriteLine("ERROR: cannot write data to frmConsole: " & ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' Logs an error message to the log
    ''' </summary>
    ''' <param name="p_functionName">The function name to be logged</param>
    ''' <param name="p_errorString">The error string.</param>
    Public Shared Sub ErrorLogWrite(ByRef p_functionName As String,
                                    ByRef p_errorString As String)
        Constants.Logger.Error(p_functionName + p_errorString)
    End Sub

    Public Shared Sub ErrorLogWrite(ByRef p_functionName As String,
                                    ByRef p_errorString As String,
                                    ByRef p_exception As Exception)
        Constants.Logger.Error(p_functionName + p_errorString, p_exception)
    End Sub

    Public Shared Sub ErrorLogWrite(ByRef p_functionName As String,
                                    ByRef p_exception As Exception)
        Constants.Logger.Error(p_functionName, p_exception)
    End Sub

    Public Shared Sub ApplicationLogWrite(p_level As LogLevel,
                                          ByRef p_functionName As String,
                                          ByRef p_logString As String)
        Select Case p_level
            Case LogLevel.InfoLevel
                Constants.Logger.Info(p_functionName + p_logString)
            Case LogLevel.WarningLevel
                Constants.Logger.Warn(p_functionName + p_logString)
            Case LogLevel.ErrorLevel
                Constants.Logger.Error(p_functionName + p_logString)
            Case LogLevel.ExtendedLevel
                If boolIsLoggingInExtendedMode = True Then
                    Constants.Logger.Info(p_functionName + p_logString)
                End If
            Case Else
        End Select
    End Sub
#Region "IDisposable Support"
    Private disposedValue As Boolean ' To detect redundant calls

    ' IDisposable
    Protected Overridable Sub Dispose(disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                CloseAndDestroyThreadingTimer(tmrAutoDeleteAndAutoMove)
                CloseAndDestroyThreadingTimer(tmrLog)
                CloseAndDestroyThreadingTimer(tmrSettings)
                ' TODO: dispose managed state (managed objects).
            End If

            ' TODO: free unmanaged resources (unmanaged objects) and override Finalize() below.
            ' TODO: set large fields to null.
        End If
        Me.disposedValue = True
    End Sub

    ' This code added by Visual Basic to correctly implement the disposable pattern.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' Do not change this code.  Put cleanup code in Dispose(disposing As Boolean) above.
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

End Class

''' <summary>
''' added: gabor.bajaki
''' modified: 2014.09.15. 19:17
''' purpose: Structure for old logging.
''' returns: ---
''' args: ---
''' possible issues: ---
''' reviewed by: gabor.bajaki
''' </summary>
Public Structure appLogItemNew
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

''' <summary>
''' added: gabor.bajaki
''' modified: 2014.09.05. 12:09
''' purpose: Property for Log Events.
''' returns: ---
''' args: ---
''' possible issues: ---
''' reviewed by: gabor.bajaki
''' </summary>
Public Class PROPERTY_LOG
    Public Property LogFile As String
    Public Property LogString As String
    Public Property LogAppend As Boolean
End Class

''' <summary>
''' added: gabor.bajaki
''' modified: 2014.09.05. 12:09
''' purpose: Property for Settings.
''' returns: ---
''' args: ---
''' possible issues: ---
''' reviewed by: gabor.bajaki
''' </summary>
Public Class PROPERTY_SETTINGS
    Public Property INIFile As String
    Public Property INISection As String
    Public Property INIKey As String
    Public Property INIValue As String
End Class