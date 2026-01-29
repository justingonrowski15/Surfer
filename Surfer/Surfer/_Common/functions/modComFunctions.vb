Option Strict Off
Option Explicit On

Imports System.Globalization
Imports System.IO
Imports System.Net.Mail
Imports System.Net.Security
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Windows.Controls.Primitives
Imports ICSharpCode.SharpZipLib.Zip
Imports VBScript_RegExp_55
Imports Match = System.Text.RegularExpressions.Match
Imports MatchCollection = System.Text.RegularExpressions.MatchCollection

<Security.SuppressUnmanagedCodeSecurity()>
Friend NotInheritable Class SafeNativeMethods
    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.17. 16:38
    ''' purpose: Prevents a default instance of the <see cref="SafeNativeMethods"/> class from being created.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>    
    Private Sub New()
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.26. 12:56
    ''' purpose: Kernel level function to get the free space on the specified disk.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="lpDirectoryName">Name of the lp directory.</param>
    ''' <param name="lpFreeBytesAvailable">The lp free bytes available to me.</param>
    ''' <param name="lpTotalNumberOfBytes">The lp total number of bytes.</param>
    ''' <param name="lpTotalNumberOfFreeBytes">The lp total number of free bytes.</param>
    ''' <returns></returns>
    <Runtime.InteropServices.DllImport("kernel32.dll", EntryPoint:="GetDiskFreeSpaceEx", SetLastError:=True, CharSet:=Runtime.InteropServices.CharSet.Unicode)>
    Friend Shared Function GetDiskFreeSpaceEx(ByVal lpDirectoryName As String, ByRef lpFreeBytesAvailable As ULong, ByRef lpTotalNumberOfBytes As ULong, ByRef lpTotalNumberOfFreeBytes As ULong) As <Runtime.InteropServices.MarshalAs(Runtime.InteropServices.UnmanagedType.Bool)> Boolean
    End Function

    <Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=Runtime.InteropServices.CharSet.Unicode, PreserveSig:=True, BestFitMapping:=False, ThrowOnUnmappableChar:=True)>
    Friend Shared Function GetVolumeInformation(<Runtime.InteropServices.MarshalAs(Runtime.InteropServices.UnmanagedType.LPTStr)> ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Integer, ByRef lpVolumeSerialNumber As Integer, ByRef lpMaximumComponentLength As Integer, ByRef lpFileSystemFlags As Integer, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Integer) As Boolean
    End Function

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.17. 18:29
    ''' purpose: Get value from INI or write if it's needed.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="lpAppName">Name of the lp application.</param>
    ''' <param name="lpKeyName">Name of the lp key.</param>
    ''' <param name="lpDefault">The lp default.</param>
    ''' <param name="lpReturnString">The lp return string.</param>
    ''' <param name="nSize">Size of the n.</param>
    ''' <param name="lpFilename">The lp filename.</param>
    ''' <returns></returns>
    <Runtime.InteropServices.DllImport("KERNEL32.DLL", EntryPoint:="GetPrivateProfileStringW", SetLastError:=True, CharSet:=Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, CallingConvention:=Runtime.InteropServices.CallingConvention.StdCall)>
    Friend Shared Function GetPrivateProfileString(lpAppName As String, lpKeyName As String, lpDefault As String, lpReturnString As String, nSize As Integer, lpFilename As String) As Integer
    End Function

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.17. 18:29
    ''' purpose: Writes value to INI.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="lpAppName">Name of the lp application.</param>
    ''' <param name="lpKeyName">Name of the lp key.</param>
    ''' <param name="lpString">The lp string.</param>
    ''' <param name="lpFilename">The lp filename.</param>
    ''' <returns></returns>
    <Runtime.InteropServices.DllImport("KERNEL32.DLL", EntryPoint:="WritePrivateProfileStringW", SetLastError:=True, CharSet:=Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, CallingConvention:=Runtime.InteropServices.CallingConvention.StdCall)>
    Friend Shared Function WritePrivateProfileString(lpAppName As String, lpKeyName As String, lpString As String, lpFilename As String) As Integer
    End Function
End Class


Public Module modComFunctions
    'General Window handling
    Public frmApplication As Window
    Public frmLoginWindow As Window
    Public objApplicationDispatcher As Threading.Dispatcher
    Public boolApplicationIsReady As Boolean = False

    'DESIGN
    Public scbBlue As New SolidColorBrush(Colors.Aqua)
    Public scbOrange As New SolidColorBrush(Colors.Orange)
    Public scbRed As New SolidColorBrush(Colors.Red)

    'For automatic logging, settings saving in another thread.
    Public clsLog As New clsComLog
    Public boolIsLoggingInExtendedMode As Boolean = False

    Public boolForceSoftwareRendering As Boolean = False
    Public boolSoftwareRendering As Boolean = True

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 12:28
    ''' purpose: Gets the tick count.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <returns></returns>
    Public Function GetTickCount() As Long
        GetTickCount = 0

        Try
            GetTickCount = Environment.TickCount
        Catch ex As Exception
            clsComLog.ErrorLogWrite("GetTickCount():", ex.ToString)
        End Try
    End Function

    'WINDOW EVENTS:
    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.26. 12:52
    ''' purpose: Moves the window.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="boolWindowCanMove">if set to <c>true</c> [variable window can move].</param>
    ''' <param name="wnd">The WND.</param>
    ''' <param name="e">The <see cref="MouseEventArgs"/> instance containing the event data.</param>
    Public Sub MoveWindow(ByVal boolWindowCanMove As Boolean, ByRef wnd As Window, ByVal e As MouseEventArgs)
        Try
            If boolWindowCanMove = False Then
                Return
            End If
            If wnd.WindowState = WindowState.Normal AndAlso e.LeftButton = MouseButtonState.Pressed Then
                wnd.DragMove()
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("MoveWindow()", ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.26. 12:52
    ''' purpose: Closes the window.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="boolWindowCanMove">if set to <c>true</c> [variable window can move].</param>
    ''' <param name="wnd">The WND.</param>
    ''' <param name="boolFinishHim">if set to <c>true</c> [variable finish him].</param>
    Public Sub CloseWindow(ByVal p_boolWindowCanMove As Boolean, ByRef p_wnd As Window, ByVal p_boolFinishHim As Boolean)
        Dim l_fName As String = "CloseWindow()"
        Try
            p_boolWindowCanMove = False
            If IsWindow = True Then
                IsWindow = False
                Dim l_msgBox As New frmMsgBox(Application.GetLanguageString("sh_langDict_00118"),
                                              Application.GetLanguageString("sh_langDict_00054"),
                                              frmMsgBox.MsgBoxType.InformationType,
                                              False)
                l_msgBox.ShowDialog()
                If l_msgBox.SelectedChoice = frmMsgBox.SelectedChoiceOk Then
                    clsComLog.CW(l_fName, "INFO: Manually close window. Bejelentkezett user : " & currentUser &
                                 " Számítógép: " & Application.GlobalVariables.UserInfo.ComputerName, False, True, False)
                    p_wnd.DispatchNow(Sub(p) p.Close())
                    If p_boolFinishHim Then
                        Application.Current.DispatchNow(Sub(p) p.Shutdown())
                    End If
                End If
            Else
                Dim l_msgBox As New frmMsgBox(Application.GetLanguageString("com_exp_074"),
                                              Application.GetLanguageString("com_qst_001"),
                                              frmMsgBox.MsgBoxType.InformationType,
                                              False)
                l_msgBox.ShowDialog()
                If l_msgBox.SelectedChoice = frmMsgBox.SelectedChoiceOk Then
                    clsComLog.CW(l_fName, "INFO: Manually close window. Bejelentkezett user : " & currentUser &
                                 " Számítógép: " & defComputerName, False, True, False)
                    p_wnd.DispatchNow(Sub(p) p.Close())
                    If p_boolFinishHim Then
                        Application.Current.DispatchNow(Sub(p) p.Shutdown())
                    End If
                End If
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.26. 12:53
    ''' purpose: Maximize the size window.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="wnd">The WND.</param>
    Public Sub MaximizeWindow(ByRef wnd As Window)
        Try
            If wnd.ResizeMode = ResizeMode.NoResize Then
                Return
            End If

            wnd.MaxWidth = SystemParameters.MaximizedPrimaryScreenWidth
            wnd.MaxHeight = SystemParameters.MaximizedPrimaryScreenHeight

            If WindowState.Normal = wnd.WindowState Then
                wnd.WindowState = WindowState.Maximized
            Else
                wnd.WindowState = WindowState.Normal
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("MaximizeWindow()", ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.26. 12:57
    ''' purpose: Exit from the Sync lock. It's for multithreaded things what use the same object at the same time, like Threading timers and stuff like that.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="objCurrentLock">The object current lock.</param>
    Public Sub ExitLock(ByRef objCurrentLock As Object)
        Try
            System.Threading.Monitor.Exit(objCurrentLock)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "ExitLock: " & ex.ToString)
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.08.26. 12:53
    ''' purpose: Prepare and send the event to tmrLog.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="intTileID">The variable tile identifier.</param>
    ''' <param name="intTileActivity">The variable tile activity.</param>
    ''' <param name="strText">The variable text.</param>
    ''' <param name="boolIsExtendedInformation">if set to <c>true</c> [variable is extended information].</param>
    ''' <param name="boolIsProblem">if set to <c>true</c> [variable is problem].</param>
    'TODO: remove this function, use ApplicationLogWrite instead
    Public Sub WriteEventLog(ByVal intTileID As Integer, ByVal intTileActivity As Integer, ByVal strText As String, ByVal boolIsExtendedInformation As Boolean, ByVal boolIsProblem As Boolean)
        Try
            If boolIsExtendedInformation = True And
                boolIsLoggingInExtendedMode = False Then

                Exit Sub
            End If

            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.ExtendedLevel,
                                          "RecorderID: " + intTileID.ToString() + " / Status: " + If(boolIsProblem, "Error", "Action"), If(intTileActivity = -1, "Generic event: ", If(intTileID = -1, "Internal event: ", "Event: ")) + strText)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("WriteEventLog", ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.15. 17:45
    ''' purpose: Sets the state of the file lock.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' Sets the state of the file lock.
    ''' </summary>
    ''' <param name="strFile">The string file.</param>
    ''' <param name="boolIsReadOnly">if set to <c>true</c> [bool is read only].</param>
    Public Sub SetFileLockState(ByVal strFile As String, ByVal boolIsReadOnly As Boolean)
        Try
            If System.IO.File.Exists(strFile) Then
                System.IO.File.SetAttributes(strFile, System.IO.File.GetAttributes(strFile) And If(boolIsReadOnly, System.IO.FileAttributes.ReadOnly, Not System.IO.FileAttributes.ReadOnly))
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("SetFileLockState", ex.ToString)
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.15. 17:44
    ''' purpose: Gets the file is read only.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="strFile">The string file.</param>
    ''' <returns></returns>
    Public Function GetFileIsReadOnly(ByVal strFile As String) As Boolean
        GetFileIsReadOnly = False

        Try
            If System.IO.File.Exists(strFile) Then
                Dim fiInfo As IO.FileInfo = New IO.FileInfo(strFile)
                GetFileIsReadOnly = fiInfo.IsReadOnly
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("SetFileLockState", ex.ToString)
        End Try
    End Function

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.08. 11:36
    ''' purpose: Deletes the selected file and return with results
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="intID">The ID for delete.</param>
    ''' <param name="strFile">The string file.</param>
    ''' <returns></returns>
    Public Function DeleteFile(ByVal intID As Integer, ByVal strFile As String) As Boolean
        DeleteFile = False

        Try
            System.IO.File.Delete(strFile)
            DeleteFile = True
        Catch ex As Exception
            WriteEventLog(intID, -1, "DeleteFile was unsuccessfull: " & ex.ToString(), True, True)
        End Try
    End Function

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.15. 16:10
    ''' purpose: 
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="intID">The int id.</param>
    ''' <param name="strCaller">The string caller.</param>
    ''' <param name="strDirectory">The string directory.</param>
    ''' <param name="strPrefix">The string prefix.</param>
    ''' <param name="dtAutoDeleteFromDate">The DateTime delete from time.</param>
    ''' <param name="strDateFormat">The format of the file DateTime.</param>
    ''' <param name="pgbAvailableSpace">The PGB available space.</param>
    ''' <param name="objAvailableSpace">The label available space.</param>
    Public Sub AutoDeleteFilesInInterval(ByVal intID As Integer, ByVal strCaller As String, ByVal strDirectory As String, ByVal strPrefix As String, ByVal dtAutoDeleteFromDate As DateTime, ByVal strDateFormat As String, ByRef pgbAvailableSpace As ProgressBar, ByRef objAvailableSpace As Object)
        Try
            If System.IO.Directory.Exists(strDirectory) Then
                WriteEventLog(intID, -1, "Check directory for AutoDelete: " & strDirectory, True, False)

                Dim strFiles() As String = System.IO.Directory.GetFiles(strDirectory, "*.*", IO.SearchOption.AllDirectories)
                Dim intFileCount As Integer = strFiles.Length
                Dim intFileCounter As Integer = 0
                For Each strFile As String In strFiles
                    Dim strFileWithoutExtension As String = System.IO.Path.GetFileNameWithoutExtension(strFile)

                    intFileCounter += 1

                    If strFileWithoutExtension.StartsWith(strPrefix) Then
                        Dim strFileRecordStart As String = strFileWithoutExtension.Remove(0, (strPrefix).Length)
                        Dim dtFileRecordStart As DateTime = DateTime.Now
                        Dim dtCheckRecordStart As DateTime
                        DateTime.TryParseExact(strFileRecordStart, strDateFormat, Nothing, Nothing, dtFileRecordStart)

                        If dtFileRecordStart < dtAutoDeleteFromDate And dtFileRecordStart <> dtCheckRecordStart Then
                            WriteEventLog(intID, -1, "AutoDelete " & strCaller & " file, because it's older then " & dtAutoDeleteFromDate & ", the file record date is " & dtFileRecordStart & ", the file is: " & strFile, True, False)

                            If DeleteFile(-1, strFile) Then
                                WriteEventLog(intID, -1, "AutoDelete " & strCaller & " file, because it's older then " & dtAutoDeleteFromDate & ", the file record date is " & dtFileRecordStart & ", the file is: " & strFile & " - Successfully deleted!", False, False)
                                Dim intProgressState As Integer = (intFileCounter / intFileCounter) * 100
                                If pgbAvailableSpace IsNot Nothing Then
                                    pgbAvailableSpace.Dispatch(Sub(p) p.Value = intProgressState)
                                End If
                                If objAvailableSpace IsNot Nothing Then
                                    If objAvailableSpace.GetType() Is GetType(Label) Then
                                        DirectCast(objAvailableSpace, Label).Dispatch(Sub(p) p.Content = Application.Current.FindResource("sh_langDict_00051") & " " & intProgressState & "%")
                                    Else
                                        objAvailableSpace = Application.Current.FindResource("sh_langDict_00051") & " " & intProgressState & "%"
                                    End If
                                End If
                            Else
                                WriteEventLog(intID, -1, "AutoDelete " & strCaller & " file, because it's older then " & dtAutoDeleteFromDate & ", the file record date is " & dtFileRecordStart & ", the file is: " & strFile & " - Delete was unsuccessfull, maybe the file is busy?", True, False)
                            End If
                        End If
                    End If
                Next

                DeleteAllIdleDirectory(intID, strDirectory)
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("AutoDeleteFilesInInterval", ex.ToString)
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.08. 11:37
    ''' purpose: Deletes all idle directory.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="intID">The ID for delete.</param>
    ''' <param name="strCurrentDirectory">The string current directory.</param>
    ''' <returns></returns>
    Public Function DeleteAllIdleDirectory(ByVal intID As Integer, ByVal strCurrentDirectory As String) As Boolean
        DeleteAllIdleDirectory = False

        Try
            Dim strDirectories() As String = System.IO.Directory.GetDirectories(strCurrentDirectory, "*", IO.SearchOption.AllDirectories)
            Array.Reverse(strDirectories)
            For Each strDirectory As String In strDirectories
                Dim strFiles() As String = System.IO.Directory.GetFiles(strDirectory, "*.*", IO.SearchOption.TopDirectoryOnly)
                Dim boolIsNotIdle As Boolean = False
                For Each strFile As String In strFiles
                    boolIsNotIdle = True
                    Exit For
                Next

                Dim strDirectoriesInDirectory() As String = System.IO.Directory.GetDirectories(strDirectory, "*", IO.SearchOption.AllDirectories)
                For Each strDirectoryInDirectory As String In strDirectoriesInDirectory
                    boolIsNotIdle = True
                    Exit For
                Next

                If Not boolIsNotIdle = True Then
                    If System.IO.Directory.Exists(strDirectory & "\") Then
                        WriteEventLog(intID, -1, "AutoDelete directory, because it's idle, the directory is: " & strDirectory, False, False)
                        System.IO.Directory.Delete(strDirectory & "\")
                        WriteEventLog(intID, -1, "AutoDelete directory, because it's idle, the directory is: " & strDirectory & " - Successfully deleted!", False, False)
                    End If
                End If
            Next

            DeleteAllIdleDirectory = True
        Catch ex As Exception
            WriteEventLog(intID, -1, "DeleteAllIdleDirectory was unsuccessfull: " & ex.ToString(), True, True)
        End Try
    End Function

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.10. 20:51
    ''' purpose: Closes the and destroy threading timer.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="tmrCurrent">The TMR current.</param>
    Public Sub CloseAndDestroyThreadingTimer(ByRef tmrCurrent As System.Threading.Timer)
        Try
            tmrCurrent.Change(-1, -1)
            tmrCurrent.Dispose()
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmSettings().CloseAndDestroyThreadingTimer", ex.ToString)
        End Try
    End Sub

    Public delCheckHardwareSpecification As New CheckHardwareSpecificationDelegate(AddressOf CheckHardwareSpecification)

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 14:03
    ''' purpose: Delegate for CheckHardwareSpecification
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="wndWindow">The WND window.</param>
    Delegate Sub CheckHardwareSpecificationDelegate(ByRef wndWindow As Window)

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 12:36
    ''' purpose: Checks the hardware specification.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="wndWindow">The WND window.</param>
    Public Sub CheckHardwareSpecification(ByRef wndWindow As Window)
        Try
            WriteEventLog(-1, -1, "Start check hardware...", False, False)
            WriteEventLog(-1, -1, "Supported hardware Tier: " & (RenderCapability.Tier >> 16), False, False)

            Dim pixelShaderVersionsTimesTen As Short() = {10, 11, 12, 13, 14, 20, 30, 40, 41, 50}
            For Each pixelShaderVersionTimesTen As Short In pixelShaderVersionsTimesTen
                Dim varDivisionNumber As Short = 10
                Dim pixelShaderMajorVersion As Short = CShort(pixelShaderVersionTimesTen \ varDivisionNumber)
                Dim pixelShaderMinorVersion As Short = CShort(pixelShaderVersionTimesTen Mod varDivisionNumber)

                WriteEventLog(-1, -1, "Supported hardware Tier: " & (RenderCapability.Tier >> 16), False, False)
                WriteEventLog(-1, -1, "Supported Pixel Shader Version " & pixelShaderMajorVersion & "." & pixelShaderMinorVersion & ": " & RenderCapability.IsPixelShaderVersionSupported(pixelShaderMajorVersion, pixelShaderMinorVersion), False, False)
                WriteEventLog(-1, -1, "Supported Software Pixel Shader Version " & pixelShaderMajorVersion & "." & pixelShaderMinorVersion & ": " & RenderCapability.IsPixelShaderVersionSupportedInSoftware(pixelShaderMajorVersion, pixelShaderMinorVersion), False, False)

                If pixelShaderMajorVersion >= 3 And RenderCapability.IsPixelShaderVersionSupported(pixelShaderMajorVersion, pixelShaderMinorVersion) Then
                    boolSoftwareRendering = False
                End If

                If Not RenderCapability.IsShaderEffectSoftwareRenderingSupported Then
                    boolSoftwareRendering = False
                End If
                WriteEventLog(-1, -1, "Supported Maximum Pixel Shader Instruction Slot " & pixelShaderMajorVersion & "." & pixelShaderMinorVersion & ": " & RenderCapability.MaxPixelShaderInstructionSlots(pixelShaderMajorVersion, pixelShaderMinorVersion), False, False)
            Next

            WriteEventLog(-1, -1, "Check for Software ShaderEffect Supporting: " & RenderCapability.IsShaderEffectSoftwareRenderingSupported, False, False)
            WriteEventLog(-1, -1, "Check for Maximum Hardware Texture Size: " & System.Windows.Media.RenderCapability.MaxHardwareTextureSize.ToString(), False, False)

            SetRenderingModeForObject(wndWindow)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("CheckHardwareSpecification", ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 12:36
    ''' purpose: Sets the rendering mode for object.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="wndWindow">The variable window.</param>
    Public Sub SetRenderingModeForObject(ByRef wndWindow As Window)
        Try
            WriteEventLog(-1, -1, "Force Software accelerate: " & boolForceSoftwareRendering, False, False)

            If (boolSoftwareRendering Or (RenderCapability.Tier >> 16) < 1) Or boolForceSoftwareRendering Then
                ' Set the caching hint option for the brush.
                RenderOptions.SetCachingHint(wndWindow, CachingHint.Cache)
                ' Set the minimum and maximum relative sizes for regenerating the tiled brush.
                ' The tiled brush will be regenerated and re-cached when its size is
                ' 0.5x or 2x of the current cached size.
                RenderOptions.SetCacheInvalidationThresholdMaximum(wndWindow, 0.5)
                RenderOptions.SetCacheInvalidationThresholdMinimum(wndWindow, 2.0)

                Dim hwndSource As Interop.HwndSource = TryCast(PresentationSource.FromVisual(wndWindow), Interop.HwndSource)
                If Not hwndSource Is Nothing Then
                    Dim hwndTarget As Interop.HwndTarget = hwndSource.CompositionTarget
                    hwndTarget.RenderMode = Interop.RenderMode.SoftwareOnly
                End If
                WriteEventLog(-1, -1, "Hardware check ended. This object is software accelerated.", False, False)
            Else
                WriteEventLog(-1, -1, "Hardware check ended. This object is hardware accelerated.", False, False)
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("SetRenderingModeForObject", ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 12:37
    ''' purpose: Does the events for loop or for work in dispatcher thread.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    Public Sub DoEvents()
        Application.Current.Dispatcher.Invoke(Threading.DispatcherPriority.SystemIdle, New Action(Sub()
                                                                                                  End Sub))
    End Sub

    'TODO: remove this function
    Public Sub WriteDebugInfo(ByVal callerIs As String, ByVal selText As String)
        Try

            Debug.Print(callerIs & ": " & selText)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "WriteDebugInfo: " & ex.ToString)
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 12:37
    ''' purpose: Checks it's numeric value or not. If not, then returns with 0.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="checkValue">The check value.</param>
    ''' <returns></returns>
    'TODO: use Integer.TryParse in the caller and remove this function, check if "123string" then the Integer.TryParse returns 0 or 123
    Public Function checkNumeric(ByRef checkValue As Object) As Integer
        checkNumeric = 0

        Try
            If IsNumeric(checkValue) Then
                checkNumeric = CInt(checkValue)
            Else : checkNumeric = 0
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkNumeric: " & ex.ToString)
        End Try
    End Function

    Public Function NowToStringForUnixTime(ByVal date_tostring As DateTime) As String
        Return date_tostring.ToString("yyyy.MM.dd HH:mm:ss")
    End Function

    Public Function HoursAndMinutesToStringForUnixTime(ByVal date_tostring As DateTime) As String
        Return date_tostring.ToString("HH:mm")
    End Function

    'TODO: use Long.TryParse in the caller and remove this function, check if "123string" then the Long.TryParse returns 0 or 123
    Public Function checkLongNumeric(ByVal checkValue As Object) As Long
        Try
            If IsNumeric(checkValue) Then
                Return CLng(checkValue)
            Else : Return 0
            End If
        Catch ex As OverflowException
            Call clsComLog.ErrorLogWrite("ERR", "checkLongNumeric OverflowException: " & ex.ToString & " " & checkValue.ToString)
            Return 0
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkLongNumeric: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function getAvailableElementString(ByRef ctlArr() As String, ByVal intIndex As Long, Optional ByVal callerIS As String = "") As String

        Dim X As String = ""

        Try
            If ctlArr.Count > intIndex Then
                X = ctlArr(intIndex)
            End If
            Return X
        Catch ex As Exception
            If isAppInIdeMode() = True Then
                Debug.Print(callerIS & " " & ctlArr.ToString & " index out of bounds: " & intIndex)
            End If
            Return ""
        End Try

    End Function

    Public Function getAvailableElementSolidBrush(ByRef ctlArr() As SolidColorBrush, ByVal intIndex As Integer, Optional ByVal callerIS As String = "") As SolidColorBrush
        Dim X As SolidColorBrush

        Try
            If ctlArr.Count > intIndex Then
                X = ctlArr(intIndex)
            End If
            Return X
        Catch ex As Exception
            If isAppInIdeMode() = True Then
                Debug.Print(callerIS & " " & ctlArr.ToString & " index out of bounds: " & intIndex)
            End If
            Return Nothing
        End Try
    End Function


    Function getAvailableElementLong(ByRef ctlArr() As Long, ByVal intIndex As Long) As Long

        Dim X As Long = 0

        Try
            If ctlArr.Count > intIndex Then
                X = ctlArr(intIndex)
            End If

            Return X
        Catch ex As Exception
            If isAppInIdeMode() = True Then
                Debug.Print(ctlArr.ToString & " index out of bounds: " & intIndex)
            End If
            Return 0
        End Try
    End Function

    Function getAvailableElementBoolean(ByRef ctlArr() As Boolean, ByVal intIndex As Integer) As Boolean

        Dim X As Boolean = False

        Try
            If ctlArr.Count > intIndex Then
                X = ctlArr(intIndex)
            End If
            Return X
        Catch ex As Exception
            Debug.Print(ctlArr.ToString & " index out of bounds: " & intIndex)
            Return False
        End Try

    End Function

    Public Function BigMod(ByVal dblNumber As Double, ByVal Modulator As Double) As Double
        Dim asString As String

        asString = CStr(dblNumber / Modulator)

        If InStr(1, asString, ".") > 0 Then
            BigMod = dblNumber - (Strings.Left(dblNumber / Modulator, InStr(1, asString, ".") - 1) * Modulator)
        Else
            BigMod = dblNumber - ((dblNumber / Modulator) * Modulator)
        End If
    End Function

    Public Function NoToHex(ByVal I As Integer) As String
        Select Case I
            Case 0 To 9
                NoToHex = CStr(I)
            Case 10
                NoToHex = "A"
            Case 11
                NoToHex = "B"
            Case 12
                NoToHex = "C"
            Case 13
                NoToHex = "D"
            Case 14
                NoToHex = "E"
            Case 15
                NoToHex = "F"
        End Select
    End Function

    Public Function ConvertDecimalToHexadecimal(ByVal Value As String) As String 'javitas
        Dim iVal As Double
        Dim temp As Double
        Dim Ret As Integer
        Dim I As Long
        Dim BinVal() As String
        Dim Strs As String = ""
        iVal = CDbl(Value)
        Do
            temp = iVal / 16
            Ret = InStr(temp, ".")
            If Ret > 0 Then
                temp = Strings.Left(temp, Ret - 1)
            End If
            Ret = BigMod(iVal, 16)
            ReDim Preserve BinVal(I)
            BinVal(I) = NoToHex(Ret)
            I = I + 1
            iVal = temp
        Loop While temp > 0
        For I = UBound(BinVal) To 0 Step -1
            Strs = Strs + CStr(BinVal(I))
        Next I
        Return Strs
    End Function

    Public Function LenB(ByVal value As Object) As Integer
        Dim uenc As New System.Text.UnicodeEncoding
        Return uenc.GetByteCount(value)
    End Function

    Public Sub setButtonActiveStyle(ByVal selButtonType As String, ByVal selButton As Button, ByVal selActiveValue As Integer)

        Dim resourceStyle As String = ""

        Try
            With selButton
                Select Case selButtonType
                    Case "menu"
                        If selActiveValue = 1 Then
                            resourceStyle = "ButtonMenuActive2"
                        Else
                            resourceStyle = "ButtonMenu"
                        End If
                    Case "clock"
                        If selActiveValue = 1 Then
                            resourceStyle = "StyleButton_Clock_Active"
                        Else
                            resourceStyle = "StyleButton_Clock"
                        End If

                    Case "mini"
                        If selActiveValue = 1 Then
                            resourceStyle = "btnMiniButtonActive"
                        Else
                            resourceStyle = "btnMiniButton"
                        End If
                    Case "normal"
                        If selActiveValue = 1 Then
                            resourceStyle = "btnNormalButtonActive"
                        Else
                            resourceStyle = "btnNormalButton"
                        End If

                    Case "function"
                        If selActiveValue = 1 Then
                            resourceStyle = "btnFunctionEnabled"
                        Else
                            resourceStyle = "btnFunction"
                        End If
                    Case "clocktoday"
                        Select Case selActiveValue
                            Case -2     ' editor inactive left (rounded)
                                resourceStyle = "btnTimeLineEmptyLeft"
                            Case -1     ' onair active left (rounded)
                                resourceStyle = "btnTimeLineFullLeft"
                            Case 0      ' inactive (future, editor)
                                resourceStyle = "btnTimeLineEmpty"
                            Case 1      ' active (past)
                                resourceStyle = "btnTimeLineFull"
                            Case 2      ' actual
                                resourceStyle = "btnTimeLineActual"
                        End Select
                End Select

                selButton.Dispatch(Sub(p) p.Style = CType(Application.Current.FindResource(resourceStyle), Style))
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setButtonActiveStyle: " & ex.ToString)
        End Try
    End Sub

    Public Sub setToggleButtonActiveStyle(ByVal selButtonType As String, ByVal selButton As ToggleButton, ByVal selActiveValue As Integer)

        Dim resourceStyle As String = ""

        Try
            With selButton
                Select Case selButtonType
                    Case "menu"
                        If selActiveValue = 1 Then
                            resourceStyle = "ToggleButtonMenuActive2"
                        Else
                            resourceStyle = "ToggleButtonMenu"
                        End If
                    Case "clock"
                        If selActiveValue = 1 Then
                            resourceStyle = "StyleButton_Clock_Active"
                        Else
                            resourceStyle = "StyleButton_Clock"
                        End If

                    Case "mini"
                        If selActiveValue = 1 Then
                            resourceStyle = "btnMiniButtonActive"
                        Else
                            resourceStyle = "btnMiniButton"
                        End If
                    Case "normal"
                        If selActiveValue = 1 Then
                            resourceStyle = "btnNormalButtonActive"
                        Else
                            resourceStyle = "btnNormalButton"
                        End If

                    Case "function"
                        If selActiveValue = 1 Then
                            resourceStyle = "btnFunctionEnabled"
                        Else
                            resourceStyle = "btnFunction"
                        End If
                    Case "clocktoday"
                        Select Case selActiveValue
                            Case -2     ' editor inactive left (rounded)
                                resourceStyle = "btnTimeLineEmptyLeft"
                            Case -1     ' onair active left (rounded)
                                resourceStyle = "btnTimeLineFullLeft"
                            Case 0      ' inactive (future, editor)
                                resourceStyle = "btnTimeLineEmpty"
                            Case 1      ' active (past)
                                resourceStyle = "btnTimeLineFull"
                            Case 2      ' actual
                                resourceStyle = "btnTimeLineActual"
                        End Select
                End Select

                selButton.Dispatch(Sub(p) p.Style = CType(Application.Current.FindResource(resourceStyle), Style))
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setButtonActiveStyle: " & ex.ToString)
        End Try
    End Sub

    '    Private Declare Function VarPtr Lib "msvbvm60.dll" Alias "VarPtr" (ByVal lpObject As String) As Integer

    '    Function StrPtr(ByVal x As String) As Integer
    '        Return VarPtr(x)
    '    End Function
    Public Function SetConditionQuery(ByVal currentIntegerList As List(Of Integer), ByVal currentDefValue As String) As String
        Dim currentQuery As String = ""
        If currentIntegerList.Count > 0 Then
            currentQuery = " AND ( "
            Dim counter As String = 1
            For Each item In currentIntegerList
                currentQuery = currentQuery & " " & currentDefValue & " = " & item & " "
                If Not counter = currentIntegerList.Count Then
                    currentQuery = currentQuery & " OR "
                End If
                counter += 1
            Next
            currentQuery = currentQuery & " ) "
        End If
        Return currentQuery
    End Function

    Public Function PrevInstance() As Boolean
        If UBound(Diagnostics.Process.GetProcessesByName(Diagnostics.Process.GetCurrentProcess.ProcessName)) > 0 Then
            Return True
        Else
            Return False
        End If
    End Function

    Public Sub setButtonStyle(ByVal btnButton As Button, ByVal varControlType As String, ByVal varStatus As String)
        Try
            Select Case varStatus.ToUpper
                Case "ON"
                    btnButton.Dispatch(Sub(p) p.Style = CType(Application.Current.FindResource(varControlType & "Active"), System.Windows.Style))
                Case "OFF"
                    btnButton.Dispatch(Sub(p) p.Style = CType(Application.Current.FindResource(varControlType & "InActive"), System.Windows.Style))
            End Select
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setButtonStyle: " & ex.ToString)
        End Try
    End Sub

    Public Sub setButtonImage(ByVal selButton As Button, ByVal selImage As Image, ByVal selImagePath As String)
        Try
            Dim strUri As String = String.Format("pack://application:,,,/42News;" + selImagePath + "") ', CurrenSelection.TitleImage
            selImage.Source = New BitmapImage(New Uri(strUri))

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setButtonImage: " & ex.ToString)
        End Try
    End Sub

    Public Sub setButtonImage_Player(ByVal selButton As Button, ByVal selImage As Image, ByVal selTextBlock As TextBlock, ByVal selImagePath As String, ByVal varMode As String)
        Try
            Dim strUri As String = String.Format("pack://application:,,,/player;" + selImagePath + "") ', CurrenSelection.TitleImage
            selImage.Dispatch(Sub(p) p.Source = New BitmapImage(New Uri(strUri)))

            selTextBlock.Text = varMode
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setButtonImage_Player: " & ex.ToString)
        End Try
    End Sub

    ' TODO: remove this function
    Public Function setCheckBox(ByRef chb As CheckBox) As Integer
        Try
            With chb
                If .IsChecked = True Then
                    'UPGRADE_WARNING: Couldn't resolve default property of object setCheckBox. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    Return 1
                Else
                    'UPGRADE_WARNING: Couldn't resolve default property of object setCheckBox. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    Return 0
                End If
            End With
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setButtonImage: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function setTextNullValue(ByRef textbox As TextBox) As Integer
        Try
            With textbox
                If IsNumeric(textbox.Text) Then
                    Return CInt(textbox.Text)
                Else : Return 0
                End If
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setTextNullValue: " & ex.ToString)
            Return 0
        End Try
    End Function
End Module

Module modComInfoSender


    Public Sub SendSettedInfo(ByVal intRadioID As Integer, ByVal intMahaszUserNameSetted As Integer, ByVal intMahaszPasswordSetted As Integer, ByVal intPlaylistUserNameSetted As Integer, ByVal intPlaylistPasswordSetted As Integer)
        Try
            If Trim(strCustomerNumber) <> "" Then
                SendInfoToWebsite("customernumber=" & strCustomerNumber & "&radioid=" & intRadioID & "&MahaszUserNameSetted=" & intMahaszUserNameSetted & "&MahaszPasswordSetted=" & intMahaszPasswordSetted & "&PlaylistUserNameSetted=" & intPlaylistUserNameSetted & "&PlaylistPasswordSetted=" & intPlaylistPasswordSetted & "&mode=reporterdata")
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("SendSettedInfo", ex.ToString())
        End Try
    End Sub

    Public Sub SendSendInfo(ByVal intRadioID As Integer, ByVal boolIsMahasz As Boolean, ByVal dtLastSendedDate As DateTime, ByVal strFileName As String, ByVal intLastSendedResult As Integer)
        Try
            If Trim(strCustomerNumber) <> "" Then
                If boolIsMahasz Then
                    SendInfoToWebsite("customernumber=" & strCustomerNumber & "&radioid=" & intRadioID & "&MahaszLastSendedDate=" & dtLastSendedDate.ToString("yyyy-MM-dd HH:mm:ss") & "&MahaszLastSendedResult=" & intLastSendedResult & "&mode=reportersend&MahaszLastFileName=" & strFileName)
                Else
                    SendInfoToWebsite("customernumber=" & strCustomerNumber & "&radioid=" & intRadioID & "&PlaylistLastSendedDate=" & dtLastSendedDate.ToString("yyyy-MM-dd HH:mm:ss") & "&PlaylistLastSendedResult=" & intLastSendedResult & "&mode=reportersend&PlaylistLastFileName=" & strFileName)
                End If
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("SendSettedInfo", ex.ToString())
        End Try
    End Sub

    Public Sub SendInfoToWebsite(ByVal strPost As String)
        Try
            Dim request As Net.WebRequest = Net.WebRequest.Create("http://www.42netmedia.com/admin/resources/date/logs.php")
            request.Method = "POST"
            'Debug.Print("POST: " & strPost)
            Dim postData As String = strPost
            Dim byteArray As Byte() = Text.Encoding.UTF8.GetBytes(postData)
            request.ContentType = "application/x-www-form-urlencoded"
            request.ContentLength = byteArray.Length

            Using dataStream As Stream = request.GetRequestStream()
                dataStream.Write(byteArray, 0, byteArray.Length)
                Dim response As Net.WebResponse = request.GetResponse()
                If CType(response, Net.HttpWebResponse).StatusCode = Net.HttpStatusCode.OK Then
                    Using reader As New StreamReader(response.GetResponseStream())
                        Dim responseFromServer As String = reader.ReadToEnd()
                        Debug.Print("Response from server: " & responseFromServer)
                    End Using
                End If
                dataStream.Close()
            End Using
        Catch ex As Exception
            clsComLog.ErrorLogWrite("SendInfoToWebsite", ex.ToString())
        End Try
    End Sub
End Module

Module modComFunctions_Ftp
    Public Function FTP_uploadFile(ByVal intRadioID As Integer, ftpServer As String, ByVal userName As String, ByVal password As String, fileName As String)
        FTP_uploadFile = "Sikeres feltöltés."
        Dim fileWithoutputPath As String

        Try
            If Trim(userName) = "" Or Trim(password) = "" Then
                FTP_uploadFile = "Sikertelen feltöltés: Hibás bejelentkezési adatok."
                SendSendInfo(intRadioID, True, DateTime.Now, fileName, -1)
                Exit Function
            End If

            'Debug.Print(fileName)
            fileWithoutputPath = GetFileNameFromPath(fileName)  ' IO.File.get  fileName.FileName

            'Debug.Print(ftpServer & "/" & fileWithoutputPath)

            Dim request As System.Net.FtpWebRequest = DirectCast(System.Net.WebRequest.Create("ftp://" & ftpServer & "/" & fileWithoutputPath), System.Net.FtpWebRequest)
            request.Credentials = New System.Net.NetworkCredential(userName, password)
            request.Method = System.Net.WebRequestMethods.Ftp.UploadFile

            Dim file() As Byte = System.IO.File.ReadAllBytes(fileName)

            Dim strz As System.IO.Stream = request.GetRequestStream()
            strz.Write(file, 0, file.Length)
            strz.Close()
            strz.Dispose()

            SendSendInfo(intRadioID, True, DateTime.Now, fileName, 1)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("FTP_uploadFile", ex.ToString())
            FTP_uploadFile = "Sikertelen feltöltés: " & ex.Message
            SendSendInfo(intRadioID, True, DateTime.Now, fileName, 0)
        End Try
    End Function
End Module

Module modComFunctions_Zip
    Public Function Zip_CompressFile(ByVal selFileName As String) As String
        Dim fileExtension As String
        Dim newFile As String

        Try
            fileExtension = Path.GetExtension(selFileName)
            newFile = Replace(selFileName, fileExtension, ".zip")

            If sFileExist2(newFile) = True Then
                Try
                    Kill(newFile)
                Catch ex As Exception
                    clsComLog.ErrorLogWrite("Zip_CompressFile can't kill " & newFile, ex.ToString())
                End Try
            End If

            Dim s As ZipOutputStream = New ZipOutputStream(File.Create(newFile))

            s.SetLevel(9) ' 0-9, 9 being the highest level of compression

            Dim buffer() As Byte

            ReDim buffer(4096)

            Dim entry As ZipEntry = New ZipEntry(Path.GetFileName(selFileName))

            entry.DateTime = DateTime.Now

            s.PutNextEntry(entry)

            Dim fs As FileStream = File.OpenRead(selFileName)
            Dim sourceBytes As Integer = 1


            Do Until (sourceBytes <= 0)
                sourceBytes = fs.Read(buffer, 0, buffer.Length)
                s.Write(buffer, 0, sourceBytes)
            Loop

            fs.Close()

            ' clean up
            s.Finish()
            s.Close()

            Return newFile

        Catch ex As Exception
            clsComLog.ErrorLogWrite("Zip_CompressFile", ex.ToString())
            Return ""
        End Try
    End Function
End Module

Module modComFolderBrowse

    Public Function GetFolder(ByVal title As String, ByVal start As String, ByVal newfolder As Boolean) As String
        Dim FolderBrowserDialog1 As New System.Windows.Forms.FolderBrowserDialog

        Try

            With FolderBrowserDialog1
                .RootFolder = Environment.SpecialFolder.Desktop
                .SelectedPath = start
                .Description = title
                .ShowNewFolderButton = newfolder
                If .ShowDialog = System.Windows.Forms.DialogResult.OK Then
                    Return .SelectedPath
                Else
                    Return ""
                End If
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetFolder: " & ex.ToString)
            Return ""
        End Try
    End Function

End Module

Module modComFunctions_Strings

    ' TODO: remove this function
    Public Function LimitTextLength(text As String, length As Integer) As String
        Try

            text = Trim(text)
            Return Left(text, length)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "LimitTextLength: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function LwrToUpprCase(ByVal edit$) As String

        Dim a$, b$, c$, i%

        Try


            If Len(Trim(edit$)) = 0 Then
                Return edit$
                Exit Function
            End If

            edit$ = edit$ + Space$(3)       'end of word match ???
            Mid$(edit$, 1, 1) = UCase(Mid(edit$, 1, 1)) 'cap first char
            If Mid$(edit$, 1, 3) = "Po " Then
                Mid$(edit$, 1, 3) = "PO " 'PO Box cap
            End If
            b$ = "NwNeSwSeIi"       'NW NE SW SE II
            If Mid$(edit$, 1, 2) = "Mc" Then
                Mid$(edit$, 3, 1) = UCase$(Mid$(edit$, 3, 1))
            End If
            If Mid$(edit$, 1, 1) > Chr(47) And Mid$(edit$, 1, 1) < Chr(58) Then
                Mid$(edit$, 2, 1) = UCase$(Mid$(edit$, 2, 1)) 'nos 0 - 9
            End If
            c$ = " >-./#&,(!@$%^*+=\|" & Chr(34)
            If InStr(c$, Mid$(edit$, 1, 1)) > 0 Then
                Mid$(edit$, 2, 1) = UCase$(Mid$(edit$, 2, 1))
            End If
            For i% = 2 To Len(edit$)
                If InStr(b$, Mid$(edit$, i%, 2)) > 0 Then
                    If Mid$(edit$, i% - 1, 1) = " " And Mid$(edit$, i% + 2, 1) = " " Then
                        Mid$(edit$, i%, 2) = UCase$(Mid$(edit$, i%, 2))
                    End If
                    i% = i% + 2
                End If
                If Mid$(edit$, i%, 4) = " of " Then 'dont cap word "of"
                    i% = i% + 2
                    GoTo skipcapchar
                ElseIf Mid$(edit$, i%, 5) = " and " Then 'dont cap word "and"
                    i% = i% + 3
                    GoTo skipcapchar

                ElseIf Mid$(edit$, i%, 5) = " c/o " Then 'dont cap abbrev c/o
                    i% = i% + 3
                    GoTo skipcapchar
                End If
                If InStr(c$, Mid$(edit$, i%, 1)) > 0 And i% < Len(edit$) Then
                    Mid$(edit$, i% + 1, 1) = UCase(Mid$(edit$, i% + 1, 1))
                End If
                If Mid$(edit$, i%, 1) = Chr(39) And Mid$(edit$, i% + 1, 1) <> "s" Then
                    Mid$(edit$, i% + 1, 1) = UCase$(Mid$(edit$, i% + 1, 1)) 'O'Malley's
                End If
                If Mid$(edit$, i%, 2) = "Mc" Then
                    Mid$(edit$, i% + 2, 1) = UCase$(Mid$(edit$, i% + 2, 1))
                End If
                If InStr("0123456789", Mid$(edit$, i%, 1)) > 0 Then 'nos 0-9
                    a$ = Mid$(edit$, i% + 1, 2)
                    If a$ <> "st" And a$ <> "th" And a$ <> "nd" And a$ <> "rd" Then
                        Mid$(edit$, i% + 1, 1) = UCase$(Mid$(edit$, i% + 1, 1)) 'no's 0-9
                    End If
                End If
skipcapchar:
            Next i%
            edit$ = RTrim$(edit$) 'trim space added earlier

            Return edit$

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "LwrToUpprCase: " & ex.ToString)
        End Try
    End Function

End Module

Module modComFunctions_File
    Public Function checkAndShowDirExistence(ByVal dirName As String) As String
        Try
            If DirExists(dirName) = True Then
                Return dirName
            Else
                Return Application.Current.FindResource("com_exp_151") & "!!! " & dirName
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkAndShowDirExistence: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function sFileExist2(ByVal FileName As String) As Boolean
        Try
            If File.Exists(FileName) = True Then
                If FileLen(FileName) = 0 Then
                    Return False
                Else
                    Return True
                End If
            Else
                Return False
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "sFileExist2: " & ex.ToString)
            Return False
        End Try
    End Function

    'TODO: remove this function
    Public Function DirExists(ByVal selPath As String) As Boolean
        Try
            Return Directory.Exists(selPath)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "DirExists: " & ex.ToString)
            Return False
        End Try

    End Function

    Public Function GetFileSize(ByVal fileName As String) As Long

        Dim fileDetail As IO.FileInfo
        Dim lngReturn As Long

        Try
            fileDetail = My.Computer.FileSystem.GetFileInfo(fileName)
            lngReturn = fileDetail.Length
            Return lngReturn
        Catch ex As Exception
            Return 0
        End Try
    End Function

    Public Sub CopyFileNew(ByVal OldFile As String, ByVal NewFile As String, ByVal pgb As ProgressBar)
        Dim m_aBuffer(1024) As Byte
        Dim m_iBytes As Int64

        Dim FS As New FileStream(OldFile, FileMode.Open, FileAccess.Read)
        Dim FW As New FileStream(NewFile, FileMode.Truncate, FileAccess.ReadWrite)

        Try
            pgb.Value = 0
            'UpdateLogWindow("File size= " & (GetFileSize(OldFile) / 1024))
            pgb.Maximum = (GetFileSize(OldFile) / 1024)


            Do While (True)
                Array.Clear(m_aBuffer, 0, m_aBuffer.Length)

                m_iBytes = FS.Read(m_aBuffer, 0, m_aBuffer.Length)
                FW.Write(m_aBuffer, 0, m_iBytes)
                pgb.Value += (m_iBytes / 1024)
                If (m_iBytes <= 0) Then
                    Exit Do
                End If
            Loop
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CopyFileNew: " & OldFile & " " & NewFile & " " & ex.ToString)
        Finally
            FS.Close()
            FW.Close()
        End Try
    End Sub

    Public Function CopyFastCircleProgressbarTotal(ByVal callerIS As String, ByVal Source As String, ByVal Destination As String) As String
        Dim buffer As String 'buffer used for copying
        Dim Pointer As Long 'position of pointer in file
        Dim PointerX100 As Long
        Dim X As Short 'used in for...next loop
        Dim Whole As Short
        Dim Part As Short

        Dim destDir As String

        Dim oldMaxPgbValue As Integer

        Dim strError As String = ""

        Try
            If sFileExist2(Source) = False Then
                Call clsComLog.ErrorLogWrite("ERR", "CopyFast: doesn't exist: " & Source)
                Return ""
                Exit Function
            End If

            destDir = GetDirFromPath(Destination)
            If Strings.Right(destDir, 1) = "\" Then
                destDir = Strings.Left(destDir, Len(destDir) - 1)
            End If

            Directory.CreateDirectory(destDir)

            If DirExists(destDir) = False Then
                Return "Nem sikerült létrehozni a " & destDir & " mappát, ellenőrizze az írási jogosultságokat"
                Exit Function
            End If

            'UPGRADE_WARNING: Screen property Screen.MousePointer has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
            'System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.WaitCursor

            If sFileExist2(Destination) = True Then
                'Call removeFileAttr(Destination)
                Kill((Destination)) 'checks if destination file exists. if it does, delete it
            End If

            FileOpen(1, Source, OpenMode.Binary)
            FileOpen(2, Destination, OpenMode.Binary)

            Whole = LOF(1) \ 20000 'number of whole 20k chunks
            Part = LOF(1) Mod 20000 'remainder at the end
            buffer = New String(Chr(0), 20000) 'buffer
            Pointer = 1 'start at position 1

            'With ProgressBar
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.min. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Minimum = 0
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Value = 0
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            ' .Maximum = LOF(1)
            oldMaxPgbValue = LOF(1)
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.Visible. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Visibility = Visibility.Visible
            ' With

            For X = 1 To Whole
                DoEvents()

                'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FileGet(1, buffer, Pointer) 'get data
                'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FilePut(2, buffer, Pointer) 'put it to destination file
                Pointer = Pointer + 20000 'put pointer 20k later
                PointerX100 = Pointer * 100
                'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                If Pointer < oldMaxPgbValue Then
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'ProgressBar.Value = Pointer
                    pgbTotal.varPGBValue = PointerX100 \ oldMaxPgbValue
                Else
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'ProgressBar.Value = ProgressBar.Maximum 'update progressbar, make sure it doesn't 
                    pgbTotal.varPGBValue = 100
                End If
            Next X

            buffer = New String(Chr(0), Part) 'copy the last bit
            'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FileGet(1, buffer, Pointer) 'get the remaining bytes at the end
            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(2, buffer, Pointer) 'put them
            'ProgressBar.value = ProgressBar.max
            FileClose()
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.Visible. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            'ProgressBar.Visibility = Visibility.Collapsed

            buffer = "" 'reclaim space
            'UPGRADE_WARNING: Screen property Screen.MousePointer has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
            'System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default

            pgbTotal.varPGBValue = 0

            Return ""

        Catch ex As Exception
            strError = "CopyFastCircleProgressbarTotal: " & callerIS & " " & Source & " -> " & Destination & " " & ex.ToString
            clsComLog.ErrorLogWrite("", strError)
            FileClose()
            Return "" & strError
        End Try
    End Function

    Public Function CopyFastCircleProgressbarSmall(ByVal callerIS As String, ByVal Source As String, ByVal Destination As String) As String
        Dim buffer As String 'buffer used for copying
        Dim Pointer As Long 'position of pointer in file
        Dim PointerX100 As Long
        Dim X As Short 'used in for...next loop
        Dim Whole As Short
        Dim Part As Short

        Dim destDir As String

        Dim oldMaxPgbValue As Integer

        Dim strError As String = ""

        Try
            If sFileExist2(Source) = False Then
                Call clsComLog.ErrorLogWrite("ERR", "CopyFast: doesn't exist: " & Source)
                Return ""
                Exit Function
            End If

            destDir = GetDirFromPath(Destination)
            If Strings.Right(destDir, 1) = "\" Then
                destDir = Strings.Left(destDir, Len(destDir) - 1)
            End If

            Directory.CreateDirectory(destDir)

            If DirExists(destDir) = False Then
                Return "Nem sikerült létrehozni a " & destDir & " mappát, ellenőrizze az írási jogosultságokat"
                Exit Function
            End If

            'UPGRADE_WARNING: Screen property Screen.MousePointer has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
            'System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.WaitCursor

            If sFileExist2(Destination) = True Then
                'Call removeFileAttr(Destination)
                Kill((Destination)) 'checks if destination file exists. if it does, delete it
            End If

            Debug.Print("Copiing: " & Destination)

            FileOpen(1, Source, OpenMode.Binary)
            FileOpen(2, Destination, OpenMode.Binary)

            Whole = LOF(1) \ 20000 'number of whole 20k chunks
            Part = LOF(1) Mod 20000 'remainder at the end
            buffer = New String(Chr(0), 20000) 'buffer
            Pointer = 1 'start at position 1

            'With ProgressBar
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.min. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Minimum = 0
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Value = 0
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            ' .Maximum = LOF(1)
            oldMaxPgbValue = LOF(1)
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.Visible. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Visibility = Visibility.Visible
            ' With

            For X = 1 To Whole
                DoEvents()

                'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FileGet(1, buffer, Pointer) 'get data
                'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FilePut(2, buffer, Pointer) 'put it to destination file
                Pointer = Pointer + 20000 'put pointer 20k later
                PointerX100 = Pointer * 100
                'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                If Pointer < oldMaxPgbValue Then
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'ProgressBar.Value = Pointer
                    pgbSmall.varPGBValue = PointerX100 \ oldMaxPgbValue
                Else
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'ProgressBar.Value = ProgressBar.Maximum 'update progressbar, make sure it doesn't 
                    pgbSmall.varPGBValue = 100
                End If
            Next X

            buffer = New String(Chr(0), Part) 'copy the last bit
            'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FileGet(1, buffer, Pointer) 'get the remaining bytes at the end
            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(2, buffer, Pointer) 'put them
            'ProgressBar.value = ProgressBar.max
            FileClose()
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.Visible. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            'ProgressBar.Visibility = Visibility.Collapsed

            buffer = "" 'reclaim space
            'UPGRADE_WARNING: Screen property Screen.MousePointer has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
            'System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default

            pgbSmall.varPGBValue = 0

            Return ""

        Catch ex As Exception
            strError = "CopyFastCircleProgressbarSmall: " & callerIS & " " & Source & " -> " & Destination & " " & ex.ToString
            clsComLog.ErrorLogWrite("", strError)
            FileClose()
            Return "" & strError
        End Try
    End Function

    Public Function CopyFastWithSelectedCircleProgressbar(ByVal callerIS As String, ByVal Source As String, ByVal Destination As String, ByVal selProgressbar As CircleProgressBarMain) As String
        Dim buffer As String 'buffer used for copying
        Dim Pointer As Long 'position of pointer in file
        Dim PointerX100 As Long
        Dim X As Short 'used in for...next loop
        Dim Whole As Short
        Dim Part As Short

        Dim destDir As String

        Dim oldMaxPgbValue As Integer

        Dim strError As String = ""

        Try
            If sFileExist2(Source) = False Then
                Call clsComLog.ErrorLogWrite("ERR", "CopyFast: doesn't exist: " & Source)
                Return ""
                Exit Function
            End If

            destDir = GetDirFromPath(Destination)
            If Strings.Right(destDir, 1) = "\" Then
                destDir = Strings.Left(destDir, Len(destDir) - 1)
            End If

            Directory.CreateDirectory(destDir)

            If DirExists(destDir) = False Then
                Return "Nem sikerült létrehozni a " & destDir & " mappát, ellenőrizze az írási jogosultságokat"
                Exit Function
            End If

            'UPGRADE_WARNING: Screen property Screen.MousePointer has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
            'System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.WaitCursor

            If sFileExist2(Destination) = True Then
                'Call removeFileAttr(Destination)
                Kill((Destination)) 'checks if destination file exists. if it does, delete it
            End If

            FileOpen(1, Source, OpenMode.Binary)
            FileOpen(2, Destination, OpenMode.Binary)

            Whole = LOF(1) \ 20000 'number of whole 20k chunks
            Part = LOF(1) Mod 20000 'remainder at the end
            buffer = New String(Chr(0), 20000) 'buffer
            Pointer = 1 'start at position 1

            'With ProgressBar
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.min. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Minimum = 0
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Value = 0
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            ' .Maximum = LOF(1)
            oldMaxPgbValue = LOF(1)
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.Visible. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            '.Visibility = Visibility.Visible
            ' With

            For X = 1 To Whole
                'DoEvents()

                'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FileGet(1, buffer, Pointer) 'get data
                'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
                FilePut(2, buffer, Pointer) 'put it to destination file
                Pointer = Pointer + 20000 'put pointer 20k later
                PointerX100 = Pointer * 100
                'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                If Pointer < oldMaxPgbValue Then
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'ProgressBar.Value = Pointer
                    selProgressbar.varPGBValue = PointerX100 \ oldMaxPgbValue
                Else
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.max. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
                    'ProgressBar.Value = ProgressBar.Maximum 'update progressbar, make sure it doesn't 
                    selProgressbar.varPGBValue = 100
                End If
            Next X

            buffer = New String(Chr(0), Part) 'copy the last bit
            'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FileGet(1, buffer, Pointer) 'get the remaining bytes at the end
            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(2, buffer, Pointer) 'put them
            'ProgressBar.value = ProgressBar.max
            FileClose()
            'UPGRADE_WARNING: Couldn't resolve default property of object ProgressBar.Visible. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
            'ProgressBar.Visibility = Visibility.Collapsed

            buffer = "" 'reclaim space
            'UPGRADE_WARNING: Screen property Screen.MousePointer has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
            'System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default

            selProgressbar.varPGBValue = 0

            Return ""

        Catch ex As Exception
            strError = "CopyFastWithSelectedCircleProgressbar: " & callerIS & " " & Source & " -> " & Destination & " " & ex.ToString
            clsComLog.ErrorLogWrite("", strError)
            FileClose()
            Return "" & strError
        End Try
    End Function


    Public Function IsFileLockedForCopy(ByVal selFile As String) As Boolean
        Dim l_returnValue As Boolean = False
        Dim di As FileInfo

        Try
            di = New FileInfo(selFile)

            Debug.Print(di.Attributes.ToString())

            If di.Attributes.ToString().Contains(FileAttributes.Temporary.ToString()) Or
               di.Attributes.ToString().Contains(FileAttributes.ReadOnly.ToString()) Or
                di.Attributes.ToString().Contains(FileAttributes.System.ToString()) Then
                l_returnValue = True
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "IsFileLockedForCopy: " & ex.ToString)
            l_returnValue = False
        End Try
        Return l_returnValue
    End Function

    Public Function IsFileLockedForCopy2(ByVal selFile As String) As Boolean

        Try
            FileOpen(1, selFile, OpenMode.Binary, OpenAccess.Read)
            FileClose()
            Return False

        Catch ex As Exception
            FileClose()
            Return True
        End Try
    End Function

    ''' <summary>
    ''' this function  create from parameter string a string that has not have any special char or anything
    ''' </summary>
    ''' <param name="p_input"></param>
    ''' <param name="p_replacement"></param>
    ''' <returns></returns>
    Public Function makeSimpleFile(p_input As String,
                                   Optional p_replacement As String = " - ",
                                   Optional p_needHungarian As Boolean = True) As String
        Dim l_fname As String = "makeSimpleFile()"
        Dim l_returnString As String = String.Empty

        Try
            ' Get invalid characters for filenames
            Dim invalidChars As String = New String(Path.GetInvalidFileNameChars())

            ' Replace invalid characters with a replacement character (default: "_")
            l_returnString = Regex.Replace(p_input, "[" & Regex.Escape(invalidChars) & "]", p_replacement)

            l_returnString = l_returnString.Replace("`", "")

            Dim normalized As String = l_returnString.Normalize(NormalizationForm.FormD)
            Dim sb As New StringBuilder()
            For Each c As Char In normalized
                Dim unicodeCategory = CharUnicodeInfo.GetUnicodeCategory(c)
                If unicodeCategory <> UnicodeCategory.NonSpacingMark Then
                    sb.Append(c)
                End If
            Next
            l_returnString = sb.ToString()

            ' Trim spaces and dots at the end (Windows does not allow them)
            l_returnString = l_returnString.Trim().TrimEnd(".")

            If p_needHungarian = False Then
                l_returnString = clearHunText(l_returnString)
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
        End Try
        ' Return the cleaned filename
        Return l_returnString
    End Function


    Public Function clearHunText(ByVal setText As String) As String
        Dim l_fname As String = "clearHunText()"
        Dim newText As String = String.Empty

        Try
            newText = setText
            newText = Replace(newText, "á", "a")
            newText = Replace(newText, "é", "e")
            newText = Replace(newText, "í", "i")
            newText = Replace(newText, "ó", "o")
            newText = Replace(newText, "ö", "o")
            newText = Replace(newText, "ő", "o")
            newText = Replace(newText, "ú", "u")
            newText = Replace(newText, "ü", "u")
            newText = Replace(newText, "ű", "u")

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "clearHunText(): " & ex.ToString)
        End Try
        Return newText
    End Function

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 13:02
    ''' purpose: Copy file with progressbar.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="strCaller">The string caller.</param>
    ''' <param name="strSource">The string source.</param>
    ''' <param name="strDestination">The string destination.</param>
    ''' <param name="pgbCurrent">The PGB current.</param>
    Public Sub CopyFast(ByRef strCaller As String, ByRef strSource As String, ByRef strDestination As String, Optional pgbCurrent As ProgressBar = Nothing)
        Dim l_fName As String = "CopyFast()"
        Try
            Dim strBuffer As String 'buffer used for copying
            Dim int64Pointer As Int64 'position of pointer in file
            Dim int64Whole As Int64
            Dim int64Part As Int64

            If System.IO.File.Exists(strSource) = False Then
                clsComLog.ErrorLogWrite(l_fName, "CopyFast: hibás forrásfájl: " & strSource)
                Exit Sub
            End If

            Dim strDestionationDirectory As String = System.IO.Path.GetDirectoryName(strDestination)

            If Not System.IO.Directory.Exists(strDestionationDirectory) Then
                System.IO.Directory.CreateDirectory(strDestionationDirectory)
            End If

            If System.IO.File.Exists(strDestination) Then
                System.IO.File.Delete(strDestination) 'checks if destination file exists. if it does, delete it
            End If

            Try
                FileOpen(1, strSource, OpenMode.Binary)
                FileOpen(2, strDestination, OpenMode.Binary)
                'File.Open(strSource, OpenMode.Binary)
                'File.Open(strDestination, OpenMode.Binary)

                int64Whole = LOF(1) \ 20000 'number of whole 20k chunks
                int64Part = LOF(1) Mod 20000 'remainder at the end
                strBuffer = New String(Chr(0), 20000) 'buffer
                int64Pointer = 1 'start at position 1

                Dim lngLOF As Long = LOF(1)
                If IsNothing(pgbCurrent) = False Then
                    pgbCurrent.Dispatch(Sub(p) p.Minimum = 0)
                    pgbCurrent.Dispatch(Sub(p) p.Value = 0)
                    pgbCurrent.Dispatch(Sub(p) p.Maximum = lngLOF)
                    pgbCurrent.Dispatch(Sub(p) p.Visibility = Visibility.Visible)
                End If
                For int64Counter As Int64 = 0 To int64Whole
                    FileGet(1, strBuffer, int64Pointer) 'get data
                    FilePut(2, strBuffer, int64Pointer) 'put it to destination file
                    int64Pointer = int64Pointer + 20000 'put pointer 20k later
                    If IsNothing(pgbCurrent) = False Then
                        If int64Pointer < lngLOF Then
                            pgbCurrent.Dispatch(Sub(p) p.Value = int64Pointer)
                        Else
                            pgbCurrent.Dispatch(Sub(p) p.Value = lngLOF) 'update progressbar, make sure it doesn't overflow
                        End If
                    End If
                Next

                strBuffer = New String(Chr(0), CInt(int64Part)) 'copy the last bit
                FileGet(1, strBuffer, int64Pointer) 'get the remaining bytes at the end
                FilePut(2, strBuffer, int64Pointer) 'put them

                FileClose()
                clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "Sikeres hanganyag masolas fajlba. Innen: " & strSource & ", Ide:" & strDestination)
                strBuffer = "" 'reclaim space
            Catch ex As Exception
                clsComLog.ErrorLogWrite("ERR", "CopyFast(" & strCaller & "): " & strSource & " -> " & strDestination & " - " & ex.ToString())
                If IsNothing(pgbCurrent) = False Then
                    pgbCurrent.Dispatch(Sub(p) p.Value = 0)
                    pgbCurrent.Dispatch(Sub(p) p.Visibility = Visibility.Visible)
                    System.IO.File.Copy(strSource, strDestination)
                    pgbCurrent.Dispatch(Sub(p) p.Value = p.Maximum)
                End If
            End Try
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, "(" & strCaller & "): " & strSource & " -> " & strDestination & " - " & ex.ToString())
        Finally
            FileClose()
        End Try
    End Sub

    ''' <summary>
    ''' added: gabor.bajaki
    ''' modified: 2014.09.05. 13:02
    ''' purpose: Copy file with progressbar.
    ''' returns: ---
    ''' args: ---
    ''' possible issues: ---
    ''' reviewed by: gabor.bajaki
    ''' </summary>
    ''' <param name="strCaller">The string caller.</param>
    ''' <param name="strSource">The string source.</param>
    ''' <param name="strDestination">The string destination.</param>
    ''' <param name="pgbCurrent">The PGB current.</param>
    Public Function CopyFastBinding(ByRef strCaller As String, ByRef strSource As String, ByRef strDestination As String, ByRef dblBindedVariable As Double) As Boolean
        CopyFastBinding = False

        Try
            Dim strBuffer As String 'buffer used for copying
            Dim int64Pointer As Int64 'position of pointer in file
            Dim int64Whole As Int64
            Dim int64Part As Int64

            If System.IO.File.Exists(strSource) = False Then
                Call clsComLog.ErrorLogWrite("CATCH-ERR", "CopyFast: hibás forrásfájl: " & strSource)
                Exit Function
            End If

            Dim strDestionationDirectory As String = System.IO.Path.GetDirectoryName(strDestination)

            If Not System.IO.Directory.Exists(strDestionationDirectory) Then
                System.IO.Directory.CreateDirectory(strDestionationDirectory)
            End If

            If System.IO.File.Exists(strDestination) Then
                System.IO.File.Delete(strDestination) 'checks if destination file exists. if it does, delete it
            End If

            Try
                FileOpen(1, strSource, OpenMode.Binary)
                FileOpen(2, strDestination, OpenMode.Binary)

                int64Whole = LOF(1) \ 20000 'number of whole 20k chunks
                int64Part = LOF(1) Mod 20000 'remainder at the end
                strBuffer = New String(Chr(0), 20000) 'buffer
                int64Pointer = 1 'start at position 1

                Dim lngLOF As Long = LOF(1)

                For int64Counter As Int64 = 0 To int64Whole
                    FileGet(1, strBuffer, int64Pointer) 'get data
                    FilePut(2, strBuffer, int64Pointer) 'put it to destination file
                    int64Pointer = int64Pointer + 20000 'put pointer 20k later

                    If int64Pointer < lngLOF Then
                        dblBindedVariable = (int64Pointer / lngLOF) * 100
                    Else
                        dblBindedVariable = 100 'update progressbar, make sure it doesn't overflow
                    End If
                Next

                strBuffer = New String(Chr(0), CInt(int64Part)) 'copy the last bit
                FileGet(1, strBuffer, int64Pointer) 'get the remaining bytes at the end
                FilePut(2, strBuffer, int64Pointer) 'put them
                FileClose()

                strBuffer = "" 'reclaim space
                CopyFastBinding = True
            Catch ex As Exception
                Call clsComLog.ErrorLogWrite("ERR", "CopyFast(" & strCaller & "): " & strSource & " -> " & strDestination & " - " & ex.ToString())
                dblBindedVariable = 0
                System.IO.File.Copy(strSource, strDestination)
                dblBindedVariable = 100
                CopyFastBinding = True
            End Try
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CopyFast(" & strCaller & "): " & strSource & " -> " & strDestination & " - " & ex.ToString())
        Finally
            FileClose()
        End Try
    End Function

    Public Function CopyThisFile(ByVal callerIs As String, ByVal sourceFile As String, ByVal targetFile As String) As Boolean
        Dim targetDirectory As String
        Try
            targetDirectory = GetDirFromPath(targetFile)
            Directory.CreateDirectory(targetDirectory)

            File.Copy(sourceFile, targetFile, True)

            Return True
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "CopyThisFile: " & callerIs & " " & sourceFile & " -> " & targetFile & " " & ex.ToString)
            Return False
        End Try
    End Function

    Public Function MoveThisFile(ByVal callerIs As String, ByVal sourceFile As String, ByVal targetFile As String) As Boolean
        Dim targetDirectory As String
        Try
            targetDirectory = GetDirFromPath(targetFile)
            Directory.CreateDirectory(targetDirectory)

            If sFileExist2(targetFile) = True Then Kill(targetFile)

            System.IO.File.Move(sourceFile, targetFile)

            Return True
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "MoveThisFile: " & callerIs & " " & sourceFile & " -> " & targetFile & " " & ex.ToString)
            Return False
        End Try

    End Function

    Public Function GetDirFromPath(ByVal path As String) As String

        Try
            Return path.Substring(0, path.LastIndexOf("\") + 1)

        Catch ex As Exception
            ' error  
            Return ""
        End Try

    End Function
    '  
    Public Function GetFileNameFromPath(ByVal path As String) As String

        Try
            Return path.Substring(path.LastIndexOf("\") + 1)
        Catch ex As Exception
            ' error  
            Return ""
        End Try

    End Function
    '  
    Public Function GetFileNameWithoutExtFromPath(ByVal path As String) As String

        Try
            Dim filename As String =
               path.Substring(path.LastIndexOf("\") + 1)
            Dim pos As Integer = filename.LastIndexOf(".")

            If pos <> -1 Then
                Return filename.Substring(0, pos)
            Else
                Return filename
            End If

        Catch ex As Exception
            ' error  
            Return ""
        End Try

    End Function
    '  
    Public Function GetExtensionFromPath(ByVal path As String) As String

        Try
            Dim pos As Integer =
                 path.LastIndexOf(".")
            If pos <> -1 Then
                Return path.Substring(pos)
            Else
                Return ""
            End If

        Catch ex As Exception
            ' error  
            Return ""
        End Try
    End Function

    '********************************
    '  WPF ProgressBar Demo
    '  Written by VBRocks, 7/28/09
    '********************************

    Public Function getCheckBoxValueInteger(ByVal chk As CheckBox) As Integer
        Try

            With chk
                If .IsChecked = True Then
                    Return 1
                Else : Return 0
                End If

            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getCheckBoxValueInteger: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function getCheckBoxInverseValueInteger(ByVal chk As CheckBox) As Integer
        Try

            With chk
                If .IsChecked = True Then
                    Return 0
                Else : Return 1
                End If

            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getCheckBoxInverseValueInteger: " & ex.ToString)
            Return 0
        End Try

    End Function

    Public Sub setCheckBoxValueFromInteger(ByVal chk As CheckBox, ByVal intValue As Integer)
        Try
            With chk
                If intValue = 1 Then
                    .IsChecked = True
                Else
                    .IsChecked = False
                End If
            End With
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setCheckBoxValueFromInteger: " & ex.ToString)
        End Try
    End Sub

    Public Sub setCheckBoxValueInverseFromInteger(ByVal chk As CheckBox, ByVal intValue As Integer)
        Try
            With chk
                If intValue = 1 Then
                    .IsChecked = False
                Else
                    .IsChecked = True
                End If
            End With
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setCheckBoxValueInverseFromInteger: " & ex.ToString)
        End Try
    End Sub

    Public Function getTextFromRTF(ByVal selRTF As RichTextBox) As String
        Try
            Dim strReturnValue As String

            strReturnValue = New TextRange(selRTF.Document.ContentStart, selRTF.Document.ContentEnd).Text
            Return strReturnValue

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getTextFromRTF: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Sub showImagePicture(ByVal selImage As Image, ByVal selFile As String)
        Try

            If sFileExist2(selFile) Then
                Dim memStream = New MemoryStream(File.ReadAllBytes(selFile))

                Dim img = New BitmapImage()
                img.BeginInit()
                img.StreamSource = memStream
                img.EndInit()
                selImage.Source = img
                'Debug.Print("existing image: " & selFile)
                selImage.Visibility = Visibility.Visible
            Else
                selImage.Source = Nothing
                Call clsComLog.ErrorLogWrite("ERR", "showImagePicture can't find image: " & selFile)
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "showImagePicture: " & ex.ToString)
        End Try
    End Sub

    Public Sub showImagePictureThatExists(ByVal selImage As Image, ByVal selFile As String)
        Dim l_fName As String = "showImagePictureThatExists()"
        Try
            Dim memStream = New MemoryStream(File.ReadAllBytes(selFile))

            Dim img = New BitmapImage()
            img.BeginInit()
            img.StreamSource = memStream
            img.EndInit()

            selImage.Source = img
            selImage.Visibility = Visibility.Visible

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Sub showPictureInImageBrush(ByVal selImage As ImageBrush, ByVal selFile As String)
        Dim l_fName As String = "showPictureInImageBrush()"
        Try
            Dim memStream = New MemoryStream(File.ReadAllBytes(selFile))

            Dim img = New BitmapImage()
            img.BeginInit()
            img.StreamSource = memStream
            img.EndInit()

            selImage.ImageSource = img

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

End Module

Module modComCreateDir
    Public Declare Function MakeSureDirectoryPathExists Lib "imagehlp.dll" (ByVal lpPath As String) As Integer
End Module

Module modComPrintFile

    Public Function printTextToFile(ByVal selFileName As String, ByVal selContents As String) As Boolean
        Dim blnReturn As Boolean = False
        Dim file_name As String
        Dim iFile As Short

        Try

            file_name = selFileName

            iFile = FreeFile()

            If sFileExist2(file_name) = True Then
                'removeFileAttr((file_name))
                Kill(file_name)
            End If

            FileOpen(iFile, file_name, OpenMode.Binary)

            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(iFile, Trim(selContents))

            FileClose(iFile)

            Return True

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "printFileToText: " & ex.ToString)
            FileClose(iFile)
            Return False
        End Try
    End Function

    Public Sub openFileShell(ByVal selFileName As String, Optional ByVal selParameters As String = "")

        Dim psi As New ProcessStartInfo()
        Try
            With psi
                .FileName = selFileName
                If Len(selParameters) > 0 Then .Arguments = selParameters
                .UseShellExecute = True
            End With

            Process.Start(psi)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "openFileShell: " & ex.ToString)
        End Try
    End Sub


    Public Sub WriteStringToFile_Security(ByVal selFile As String, ByVal selValue As String)

        Dim file_name As String
        Dim iFile As Short

        Try
            file_name = selFile

            iFile = FreeFile()

            If sFileExist2(file_name) = True Then
                'removeFileAttr((file_name))
                Kill(file_name)
            End If

            FileOpen(iFile, file_name, OpenMode.Binary)

            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(iFile, Trim(selValue))

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "WriteStringToFile_Security: " & ex.ToString)
        Finally
            FileClose(iFile)
        End Try
    End Sub

End Module

Module modComUnixTime
    Public defTimeZone As Short

    Public Function checkIfIsValidDate(ByVal selDate As Nullable(Of DateTime), Optional ByVal callerIs As String = "") As Boolean

        Try
            Return selDate.HasValue

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkIfIsValidDate: " & ex.ToString)
            Return False
        End Try
    End Function

    Public Function DateTimeToString(ByVal selDate As Nullable(Of DateTime), Optional ByVal callerIs As String = "") As String
        Try
            If selDate.HasValue = False Then
                Call clsComLog.ErrorLogWrite("ERR", "convertDateTimeToHunStringFormat: date is null (" & callerIs & ")")
                Return ""
            End If

            Return Format(selDate, "yyyy.MM.dd")

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "DateTimeToString: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function FormatDateTimeIfSet(ByVal selDate As Nullable(Of DateTime), ByVal dtFormat As DateFormat, Optional ByVal callerIS As String = "") As String '  Optional ByVal callerIs As String = "") As String
        Try
            If selDate.HasValue = False Then
                Call clsComLog.ErrorLogWrite("ERR", "FormatDateTimeIfSet callerIS: " & callerIS)
                Return ""
            End If

            Return FormatDateTime(selDate, dtFormat)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "FormatDateTimeIfSet: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function DateTimeTo4DigitString(ByVal selDate As Nullable(Of DateTime), Optional ByVal callerIs As String = "") As String
        Try
            If selDate.HasValue = False Then
                Call clsComLog.ErrorLogWrite("ERR", "convertDateTimeToHunStringFormat: date is null (" & callerIs & ")")
                Return ""
            End If

            Return Format(selDate, "yyMMdd")

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "DateTimeTo4DigitString: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function StringToDateTime(ByVal selDateString As String, Optional ByVal callerIs As String = "") As DateTime
        Try
            If Len(Trim(selDateString)) > 0 Then
                Return DateTime.Parse(selDateString)
            Else
                Call clsComLog.ErrorLogWrite("ERR", "StringToDateTime: date string is empty, value: " & selDateString & " (" & callerIs & ")")
                Return Nothing
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "StringToDateTime: " & selDateString & " " & callerIs & " " & ex.ToString)
            Return Nothing
        End Try
    End Function

    Public Function ValidDateString(ByVal selDateString As String, Optional ByVal callerIs As String = "") As String
        Dim l_fName As String = "ValidDateString()"
        Dim l_returnValue As String = String.Empty

        Try
            If Len(Trim(selDateString)) > 0 Then
                l_returnValue = Format(DateTime.Parse(selDateString), "yyyy.MM.dd")
            Else
                clsComLog.ApplicationLogWrite(clsComLog.LogLevel.WarningLevel,
                                              l_fName,
                                              "Date string is empty, value: " & selDateString & " caller: (" & callerIs & ")")
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

        Return l_returnValue
    End Function

    Function makeNormalDateFormShortDottedDate(ByVal selDate As String) As String

        Dim strReturn As String

        Try
            ' "12.09.15"
            strReturn = CStr(DateSerial(CInt("20" & Left(selDate, 2)), CInt(Mid(selDate, 4, 2)), CInt(Right(selDate, 2))))
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "makeNormalDateFormShortDottedDate: " & ex.ToString)
            Return False
        End Try
    End Function

    Function getShortDateFormat(ByVal selDate As String) As String

        Dim resultDate As String

        Try
            resultDate = Replace(selDate, ".", "/")
            resultDate = Replace(resultDate, " ", "")
            resultDate = Format(resultDate, "yyMMdd")

            Return resultDate
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getShortDateFormat: " & ex.ToString)
            Return False
        End Try
    End Function

    Function NormalToUnix(ByVal d1 As Object, Optional ByVal callerIS As String = "") As Long

        Dim d1Conv As DateTime
        Dim d1String As String = ""
        Dim ssv As Integer

        Try
            'If InStr(MustCheckThisFormat(Now, DateFormat.ShortDate), "/") > 0 Then
            '    d1Conv = CDate(Replace(d1, ".", "/"))
            'Else
            '    d1Conv = CDate(d1)
            'End If

            d1Conv = DateTime.Parse(d1)

            ssv = (DateDiff(DateInterval.Second, #1/1/1970#, d1Conv))

            ' date correction
            ' TODO: miért van ez itt?
            If Not callerIS = "newss" Then ssv = ssv - 7200

            Return ssv
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "NormalToUnix: " & callerIS & " " & d1.ToString & " " & ex.ToString)
            Return 0
        End Try
    End Function

    Function UnixToNormal(ByVal dVar As Integer, Optional ByVal NeedToAdd2Hour As Boolean = True) As String
        Dim VBDate As DateTime
        Dim returnString As String

        Try
            If NeedToAdd2Hour Then
                VBDate = DateAdd(DateInterval.Second, dVar + 7200, #1/1/1970#)
                returnString = FormatDateTimeIfSet(VBDate, DateFormat.ShortDate, "UnixToNormal") & " " & Format(VBDate, "HH:mm:ss") 'Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
            Else
                VBDate = DateAdd(DateInterval.Second, dVar, #1/1/1970#)
                returnString = FormatDateTimeIfSet(VBDate, DateFormat.ShortDate, "UnixToNormal") & " " & Format(VBDate, "HH:mm:ss") 'Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
            End If
            Return returnString

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "UnixToNormal: " & ex.ToString)
            Return ""
        End Try
    End Function

    Function UnixToDateTimeNormal(ByVal dVar As Double) As DateTime
        Dim VBDate As DateTime
        Dim returnString As String

        Try
            VBDate = DateAdd(DateInterval.Second, dVar, #1/1/1970#)
            Return VBDate

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "UnixToDateTime: " & ex.ToString)
            Return ""
        End Try
    End Function

    Function UnixToDateTime(ByVal dVar As Double) As DateTime
        Dim VBDate As DateTime = Nothing

        Try
            VBDate = DateAdd(DateInterval.Second, dVar + 7200, #1/1/1970#)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "UnixToDateTime: " & ex.ToString)
        End Try
        Return VBDate
    End Function

    Function UnixToNormal_Day_WithPoint(ByVal dVar As Long) As String

        Dim VBDate As DateTime
        Dim returnString As String

        Try
            VBDate = DateAdd(DateInterval.Second, dVar + 7200, #1/1/1970#)
            returnString = Format(VBDate, "yyyy.MM.dd.")
            Return returnString

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "UnixToNormal_Day_WithPoint: " & ex.ToString)
            Return ""
        End Try
    End Function

    Function NormalToUnix_Greenwich(ByVal d1 As Object, Optional ByVal callerIS As String = "") As Integer

        Dim d1Conv As DateTime
        Dim ssv As Long

        Try
            'If IsDate(d1) = False Then
            '    d1Conv = CDate(Replace(d1, ".", "/"))
            'Else
            '    d1Conv = d1
            'End If

            d1Conv = DateTime.Parse(d1)

            If d1Conv.IsDaylightSavingTime = True Then
                d1Conv = DateAdd(DateInterval.Hour, -1, d1Conv)
            End If
            ssv = DateDiff(DateInterval.Second, #1/1/1970#, d1Conv)

            Return ssv

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "NormalToUnix_Greenwich: " & callerIS & " " & ex.ToString)
            Return 0
        End Try
    End Function

    Function UnixToNormal_Greenwich(ByVal dVar As Long) As String

        Dim VBDate As DateTime
        Dim returnString As String

        Try
            VBDate = DateAdd(DateInterval.Second, dVar, #1/1/1970#)
            If VBDate.IsDaylightSavingTime = True Then
                VBDate = DateAdd(DateInterval.Hour, 1, VBDate)
            End If

            returnString = FormatDateTimeIfSet(VBDate, DateFormat.ShortDate, "UnixToNormal_Greenwich") & " " & Format(VBDate, "HH:mm:ss")
            Return returnString

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "UnixToNormal_Greenwich: " & ex.ToString)
            Return ""
        End Try
    End Function



    Public Function showNormalTimeFromUnixTime_OnlyDate(ByVal selUnixTime As Long) As String

        Dim resultString

        Try
            If selUnixTime > 0 Then
                resultString = FormatDateTimeIfSet(UnixToNormal(selUnixTime), DateFormat.ShortDate, "showNormalTimeFromUnixTime_OnlyDate")
            Else
                resultString = ""
            End If

            Return resultString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "showNormalTimeFromUnixTime_OnlyDate: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function showNormalTimeFromUnixTime_DateAndTime(ByVal selUnixTime As Long) As String
        Dim resultString

        Try
            If selUnixTime > 0 Then
                resultString = UnixToNormal(selUnixTime)
            Else
                resultString = ""
            End If
            Return resultString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "showNormalTimeFromUnixTime_DateAndTime: " & ex.ToString)
            Return ""
        End Try
    End Function

End Module

Module modComUniqID
    Public Function GetCurrentUniqueTick(ByVal currentTick As Long, Optional boolIsLong As Boolean = False)
        Dim lngCurrentTick As Long = GetCurrentTick(boolIsLong)

        Do While lngLastTick = lngCurrentTick Or lngLastTick = 0 Or currentTick = lngLastTick
            lngLastTick = GetCurrentTick(boolIsLong)
        Loop

        Return lngLastTick
    End Function

    Public Function GetCurrentTick(Optional boolIsLong As Boolean = False)
        Return If(boolIsLong, DateTime.UtcNow.Ticks, Math.Round(Math.Sqrt(Strings.Mid(DateTime.UtcNow.Ticks, 4, 9) & Strings.Mid(DateTime.UtcNow.Ticks, 4, 9))))
    End Function

    Public Function checkAndCreatePlaylistUniqID(ByVal selText As String) As String

        Dim checkString As String
        Dim sId As String

        Try
            checkString = Trim$(selText)

            If Len(checkString) = 36 Then
                Return selText
            Else
                sId = createPlaylistUniqID()
                'Call GenUuid(sId)
                Return sId
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkAndCreatePlaylistUniqID: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function createPlaylistUniqID() As String

        Dim sGUID As String

        sGUID = ""

        Try
            sGUID = System.Guid.NewGuid.ToString()
            'Call GenUuid(sId)
            Return sGUID
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "createPlaylistUniqID: " & ex.ToString)
            Return ""
        End Try
    End Function



End Module

Module modComTimeFunctions
    Declare Auto Function GetSystemTime Lib "Kernel32.dll" _
        (ByRef lpSystemTime As SYSTEMTIME) As UInt32

    Public Structure SYSTEMTIME
        Public wYear As UInt16
        Public wMonth As UInt16
        Public wDayOfWeek As UInt16
        Public wDay As UInt16
        Public wHour As UInt16
        Public wMinute As UInt16
        Public wSecond As UInt16
        Public wMilliseconds As UInt16
    End Structure

    Private theTime As SYSTEMTIME
    Private theTime2 As SYSTEMTIME

    'returns the time as a string, the time is in GMT.
    Public Function getTheTime() As String
        Dim strReturn As String
        Try
            GetSystemTime(theTime)
            strReturn = theTime.wHour + theTime.wMinute + theTime.wSecond + theTime.wMilliseconds
            Return strReturn
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Public Function getTheTimeMS() As Long
        Dim lngReturn As Long
        Try
            GetSystemTime(theTime)
            lngReturn = theTime.wMilliseconds
            Return lngReturn
        Catch ex As Exception
            Return 0
        End Try
    End Function

    Public Function getTheTimeInMS() As Long
        Dim lngReturn As Long

        Try
            GetSystemTime(theTime)
            lngReturn = (((Hour(Now) * 3600) + (Minute(Now) * 60) + Second(Now)) * 1000) + theTime.wMilliseconds
            Return lngReturn
        Catch ex As Exception
            Return 0
        End Try
    End Function

    Public Function GetFormatedTimeWithMs() As String
        Dim strReturn As String
        Try
            GetSystemTime(theTime2)
            strReturn = Now & "." & Format(theTime2.wMilliseconds, "000")
            Return strReturn
        Catch ex As Exception
            Return ""
        End Try
    End Function

End Module

Module modComPuterIP
    Public Function getFirstIPAddressFromHost() As String

        Dim strHostName As String
        Dim strIPAddress As String
        Try
            strHostName = System.Net.Dns.GetHostName()
            strIPAddress = System.Net.Dns.GetHostEntry(strHostName).AddressList(0).ToString()
            Return strIPAddress
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getFirstIPAddressFromHost: " & ex.ToString)
            Return ""
        End Try
    End Function

End Module

Module modComTimeAll
    Public Function GetTimeOwnFormatted(ByVal length As Long) As String

        Dim hrs As String
        Dim mins As String
        Dim secs As String

        Try
            hrs = Format(DateAdd("s", (length / 1000), "00"), "hh")
            mins = Format(DateAdd("s", (length / 1000), "00"), "mm")
            secs = Format(DateAdd("s", (length / 1000), "00"), "ss")

            Return GetThisLangText(Application.Current.FindResource("com_exp_152"), "" & hrs & "|" & mins & "|" & secs)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetTimeOwnFormatted: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetDay(ByVal dattime As DateTime) As String
        Dim myweekday As Integer
        Dim myday As String = String.Empty

        Try
            myweekday = Weekday(dattime, vbSunday)

            Select Case myweekday
                Case 1
                    myday = Application.Current.FindResource("com_dno_001")
                Case 2
                    myday = Application.Current.FindResource("com_dno_002")
                Case 3
                    myday = Application.Current.FindResource("com_dno_003")
                Case 4
                    myday = Application.Current.FindResource("com_dno_004")
                Case 5
                    myday = Application.Current.FindResource("com_dno_005")
                Case 6
                    myday = Application.Current.FindResource("com_dno_006")
                Case 7
                    myday = Application.Current.FindResource("com_dno_007")
            End Select

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetDay: " & ex.ToString)
            myday = String.Empty
        End Try

        Return myday
    End Function

    Public Function GetTimeOwnFormatted_ShorterDesc(ByVal length As Long) As String

        Dim dispLength As String

        Try
            dispLength = Format(DateAdd("s", (length / 1000), "00"), "hh") & " h " &
                        Format(DateAdd("s", (length / 1000), "00"), "mm") & " m " &
                        Format(DateAdd("s", (length / 1000), "00"), "ss") & " s"

            Return dispLength
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetTimeOwnFormatted_ShorterDesc: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function setDblTime(ByVal dateText As String)
        Return Format(dateText, "yyyymmdd,hhmmss")
    End Function

    Public Function IsTime2(ByVal time As Object) As Boolean
        '*****************************************************************
        '* This subroutine determines if a value is a valid time
        '* (not  date).
        '************************************************************
        Dim blnReturn As Boolean

        Try
            If IsDate(time) = True Then
                If CStr(time) Like "*#*.*#*" = False Then
                    If Fix(CDate(time)) = 0 Then
                        If CStr(time) Like "1[3-9]*[aApP]*" = False Then
                            If CStr(time) Like "2[0-3]*[aApP]*" = False Then
                                blnReturn = True
                            End If
                        End If
                    End If
                End If
            End If

            Return blnReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "IsTime2: " & ex.ToString)
            Return False
        End Try
    End Function
    Public Function GetTimeWithHour(ByVal dSeconds As Double) As String
        Dim strReturn As String
        Try
            strReturn = Format(DateAdd("s", dSeconds, "0:00:00"), "HH:mm:ss")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetTimeWithHour: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortTime(ByVal dSeconds As Double) As String
        Dim strReturn As String = "00:00"
        Try
            If dSeconds >= 0 Then
                If dSeconds < 3600 Then
                    strReturn = Format(DateAdd("s", dSeconds, "00:00"), "mm:ss")
                Else
                    strReturn = Format(DateAdd("s", dSeconds, "0:00:00"), "H:mm:ss")
                End If
            End If

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortTime: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortTimeFromMS(ByVal dMilliseconds As Long) As String
        Dim strReturn As String = "00:00"
        Try
            If dMilliseconds >= 0 Then
                If dMilliseconds < 3600000 Then
                    strReturn = New DateTime(1970, 1, 1).AddMilliseconds(dMilliseconds).ToString("mm:ss")
                Else
                    strReturn = New DateTime(1970, 1, 1).AddMilliseconds(dMilliseconds).ToString("HH:mm:ss")
                End If
            End If

            Return strReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortTimeFromMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortTimeOnlyHHmm(ByVal dSeconds As Double) As String
        Dim strReturn As String = "00:00"
        Try
            If dSeconds >= 0 Then
                strReturn = Format(DateAdd("s", dSeconds, "00:00"), "HH:mm")
            End If

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortTimeOnlyMMSS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortMSTime(ByVal dSeconds As Double) As String
        Dim msTime As Long
        Dim strReturn As String = "00:00.000"

        Try
            If dSeconds >= 0 Then
                msTime = Int(dSeconds * 1000)
                strReturn = Format(DateAdd("s", dSeconds, "00:00"), "mm:ss") & "." & Format(Right$(dSeconds, 3), "000")
            End If

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortMSTime: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetLengthWithMS(ByVal dMiliSeconds As Long) As String
        Dim strReturn As String = "00. 00:00:00.000"
        Try
            Dim dtNormal As DateTime = DateTime.ParseExact("1970.01.01 00:00:00", "yyyy.MM.dd HH:mm:ss", Nothing)
            Dim dtCurrent As DateTime = DateTime.ParseExact("1970.01.01 00:00:00", "yyyy.MM.dd HH:mm:ss", Nothing).AddMilliseconds(dMiliSeconds)

            If dMiliSeconds >= 0 Then
                strReturn = (dtCurrent - dtNormal).ToString("dd\.\ hh\:mm\:ss\.fff")
            End If

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetLengthWithMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetTimeWithMS(ByVal dMiliSeconds As Long) As String
        Dim strReturn As String = "00:00:00.000"
        Try
            If dMiliSeconds >= 0 Then
                strReturn = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00:00"), "HH:mm:ss") & "." & Right$(Format(dMiliSeconds, "000"), 3)
            End If

            Return strReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetTimeWithMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetTimeWithOneMS(ByVal dMiliSeconds As Long) As String
        Dim strReturn As String = "00:00:00.000"
        Try
            If dMiliSeconds >= 0 Then
                strReturn = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00:00"), "HH:mm:ss") & "." & Format(Left(Right(dMiliSeconds, 3), 1), "0")
            End If

            Return strReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetTimeWithOneMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortTimeWithMS(ByVal dMiliSeconds As Long) As String
        Dim strReturn As String = "00:00:00.000"
        Try
            If dMiliSeconds >= 0 Then
                strReturn = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00"), "mm:ss") & "." & Right$(Format(dMiliSeconds, "000"), 3)
            End If

            Return strReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortTimeWithMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    'Public Function GetTimeFromMilliseconds(ByVal Milliseconds As Long) As String
    '    Dim dSeconds As Single

    '    On Error Resume Next

    '    dSeconds = Milliseconds / 1000

    '    GetTimeFromMilliseconds = Format(DateAdd("s", dSeconds, "00:00:00"), "HH:nn:ss") & "." & Format(Left$(Right$(Milliseconds, 3), 1), "0")
    'End Function

    'Public Function GetShortTimeWithMS(ByVal dMiliSeconds As Long) As String
    '    Dim strReturn As String = "00:00.000"
    '    Try
    '        If dMiliSeconds >= 0 Then
    '            strReturn = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00"), "mm:ss") & "." & Format(Right$(dMiliSeconds, 3), "000")
    '        End If

    '        Return strReturn
    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "GetShortTimeWithMS: " & ex.ToString)
    '        Return ""
    '    End Try
    'End Function

    Public Function GetShortTimeWithShortMS(ByVal dMiliSeconds As Long) As String
        Dim strReturn As String = "00:00.0"
        Try
            If dMiliSeconds >= 0 Then
                strReturn = Format(DateAdd("s", (dMiliSeconds / 1000), "00:00"), "mm:ss") & "." & Format(Left$(Right$(dMiliSeconds, 3), 1), "0")
            End If

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortTimeWithShortMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortMSTime2(ByVal dSeconds As Double) As String
        Dim msTime As Long
        Dim strReturn As String = "00:00.00"

        Try
            If dSeconds >= 0 Then
                msTime = Int(dSeconds * 1000)
                strReturn = Format(DateAdd("s", dSeconds, "00:00"), "mm:ss") & "." & Format(Left$(Right$(msTime, 3), 2), "00")
            End If

            Return strReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortMSTime2: " & ex.ToString)
            Return ""
        End Try
    End Function

    'Public Function GetShortTimeFromMS(ByVal miliseconds As Long) As String
    '    Dim hour As Single, min As Single, ms As Single, sec As Single
    '    Dim strReturn As String

    '    Try
    '        ms = miliseconds / 1000
    '        hour = ms / 3600
    '        min = Int((ms Mod 3600) / 60)
    '        sec = (ms Mod 3600) Mod 60
    '        strReturn = Format(min, "00") & ":" & Format(ms, "00")
    '        Return strReturn
    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "GetShortTimeFromMS: " & ex.ToString)
    '        Return ""
    '    End Try
    'End Function

    Public Function GetSecFromMS(ByVal miliseconds As Long) As String
        Dim ms As Single
        Dim strReturn As String

        Try
            ms = miliseconds / 1000
            strReturn = Int(ms)
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetSecFromMS: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetJustMSTime(ByVal dSeconds As Double) As String
        Dim msTime As Long
        Dim strReturn As String

        Try
            msTime = Int(dSeconds * 1000)
            strReturn = "." & Format(Left$(Right$(msTime, 3), 3), "000")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetJustMSTime: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetHours(ByVal seconds As Double) As String
        Dim hour As Single, min As Single, sec As Single
        Dim strReturn As String

        Try
            hour = seconds / 60 / 60
            sec = seconds Mod 60
            min = (hour - Int(hour)) * 60

            strReturn = Format(Int(hour), "00")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetHours: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetMins(ByVal seconds As Double) As String
        Dim hour As Single, min As Single, sec As Single
        Dim strReturn As String
        Try

            hour = seconds / 60 / 60
            sec = seconds Mod 60
            min = (hour - Int(hour)) * 60

            strReturn = Format(Int(min), "00")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetMins: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetSecs(ByVal seconds As Double) As String
        Dim hour As Single, min As Single, sec As Single
        Dim strReturn As String

        Try
            hour = seconds / 60 / 60
            sec = seconds Mod 60
            min = (hour - Int(hour)) * 60

            strReturn = Format(Int(sec), "00")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetSecs: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function GetShortSecTime(ByVal seconds As Double) As String
        Dim hour As Single, min As Single, sec As Single
        Dim strReturn As String
        Try

            hour = seconds / 60 / 60
            sec = seconds Mod 60
            min = (hour - Int(hour)) * 60

            strReturn = Format(Int(sec), "00")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "GetShortSecTime: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function SecondsToTime(ByVal dSeconds As Double, Optional ByVal callerIS As String = "") As String
        Dim strReturn As String
        Try
            If dSeconds < 0 Then dSeconds = 0
            strReturn = Format(DateAdd("s", dSeconds, "00:00:00"), "HH:mm:ss")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SecondsToTime " & callerIS & " seconds: " & dSeconds & " " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function SecondsToShortTime(ByVal dSeconds As Double) As String
        Dim strReturn As String
        Try
            strReturn = Format(DateAdd("s", dSeconds, "00:00"), "mm:ss")
            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SecondsToShortTime: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function TimeToSecondsNew(ByRef p_timeString As String) As Integer
        Dim l_returnValue As Integer = 0

        Try
            Dim l_epoch As DateTime = New DateTime(1970, 1, 1, 0, 0, 0, 0)
            Dim l_toConvert As DateTime = DateTime.Parse("1/1/1970 " & p_timeString)

            l_returnValue = DateDiff(DateInterval.Second, l_epoch, l_toConvert)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("TimeToSecondsNew", ex.ToString)
        End Try

        Return l_returnValue
    End Function



    ''''' Long
    Public Function TimeToSeconds(ByVal dattime As String) As Long
        Dim lngReturn As Long
        Try
            If Len(dattime) = 0 Then
                lngReturn = 0
            Else : lngReturn = (Hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)
            End If
            Return lngReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "TimeToSeconds: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function ShortTimeToSeconds(ByVal shortTime As String) As Long
        Dim lngReturn As Long
        Dim dattime As DateTime

        Try
            If shortTime = "" Or shortTime = "__:__" Then
                Return 0
                Exit Function
            End If

            dattime = "00:" & shortTime
            ShortTimeToSeconds = (Hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)
            Return lngReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "ShortTimeToSeconds: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function ShortTimeToMS(ByVal shortTime As String) As Long
        Dim lngReturn As Long
        Dim dattime As DateTime

        Try
            If shortTime = "" Or shortTime = "__:__" Then
                Return 0
                Exit Function
            End If

            dattime = "00:" & shortTime

            lngReturn = ((Hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)) * 1000
            Return lngReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "ShortTimeToMS: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function TimeToMS(ByVal dattime As String) As Long
        Dim lngReturn As Long

        Try
            lngReturn = (((Hour(dattime) * 3600) + (Minute(dattime) * 60) + Second(dattime)) * 1000)
            Return lngReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "TimeToMS: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function IsTime(ByVal sTime As String) As Boolean
        Dim blnReturn As Long

        Try
            If Left$(Trim$(sTime), 1) Like "#" Then
                blnReturn = IsDate(DateTime.Today & " " & sTime)
            End If
            Return blnReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "IsTime: " & ex.ToString)
            Return False
        End Try
    End Function
End Module

Module modComFileInUse
    Public Function FileInUse(ByVal sFile As String) As Boolean
        If System.IO.File.Exists(sFile) Then
            Try
                Dim F As Short = FreeFile()
                FileOpen(F, sFile, OpenMode.Binary, OpenAccess.ReadWrite, OpenShare.LockReadWrite)
                FileClose(F)
                Return False
            Catch
                Return True
            End Try
        Else
            Return True
        End If
    End Function

    Public Function FileInUseVoice(ByVal selFile As String) As Boolean 'ByVal e As System.IO.FileSystemEventArgs
        Try
            Dim FS As IO.FileStream = IO.File.Open(selFile, IO.FileMode.Open, IO.FileAccess.Read, IO.FileShare.None)
            FS.Close()
            FS.Dispose()
            FS = Nothing
            Return False
        Catch
            Return True
        End Try
    End Function

End Module

Module modCom42Paths
    Function get42SoundDir(ByVal flag As String, ByVal playID As Long) As String

        Dim ID As String
        Dim strReturn As String

        Try
            ID = Trim$(Str(playID))
            strReturn = ""
            Select Case Len(ID)
                Case 1
                    strReturn = flag & "0000000"
                Case 2
                    strReturn = flag & "0000000"
                Case 3
                    strReturn = flag & "0000" & Left$(ID, 1) & "00"
                Case 4
                    strReturn = flag & "000" & Left$(ID, 2) & "00"
                Case 5
                    strReturn = flag & "00" & Left$(ID, 3) & "00"
                Case 6
                    strReturn = flag & "0" & Left$(ID, 4) & "00"
                Case 7
                    strReturn = flag & Left$(ID, 5) & "00"
                Case Else
                    strReturn = ""
            End Select

            Return (strReturn)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "get42SoundDir: " & ex.ToString)
            Return ""
        End Try
    End Function

    Function get42SoundID(ByVal flag As String, ByVal playID As Long) As String

        Dim ID As String
        Dim strReturn As String

        Try
            ID = Trim$(Str(playID))
            strReturn = ""

            Select Case Len(ID)
                Case 1
                    strReturn = flag & "000000" & ID
                Case 2
                    strReturn = flag & "00000" & ID
                Case 3
                    strReturn = flag & "0000" & ID
                Case 4
                    strReturn = flag & "000" & ID
                Case 5
                    strReturn = flag & "00" & ID
                Case 6
                    strReturn = flag & "0" & ID
                Case 7
                    strReturn = flag & ID
                Case Else
                    strReturn = ""
            End Select

            Return strReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "get42SoundID: " & ex.ToString)
            Return ""
        End Try
    End Function

    Function get42SoundPath(ByVal flag As String, ByVal playID As Long) As String

        Dim ID As String = playID.ToString()
        Dim strReturn As String = String.Empty

        Try
            Select Case Len(ID)
                Case 1
                    strReturn = flag & "0000000" & "\" & flag & "000000" & ID
                Case 2
                    strReturn = flag & "0000000" & "\" & flag & "00000" & ID
                Case 3
                    strReturn = flag & "0000" & Left$(ID, 1) & "00" & "\" & flag & "0000" & ID
                Case 4
                    strReturn = flag & "000" & Left$(ID, 2) & "00" & "\" & flag & "000" & ID
                Case 5
                    strReturn = flag & "00" & Left$(ID, 3) & "00" & "\" & flag & "00" & ID
                Case 6
                    strReturn = flag & "0" & Left$(ID, 4) & "00" & "\" & flag & "0" & ID
                Case 7
                    strReturn = flag & Left$(ID, 5) & "00" & "\" & flag & ID
                Case Else
                    strReturn = String.Empty
            End Select

        Catch ex As Exception
            clsComLog.ErrorLogWrite("ERR", "get42SoundPath: " & ex.ToString)
            strReturn = String.Empty
        End Try
        Return strReturn
    End Function

    Public Function getTotalPathBySoundPath(ByVal flgItem As String, ByVal sndPath As String) As String
        Dim l_fname As String = "getTotalPathBySoundPath(): "
        Dim strReturn As String = String.Empty

        Try
            Select Case flgItem
                Case "D"
                    strReturn = Path.Combine(defSongPath, Trim(sndPath) & "." & defSongExt)
                Case "S"
                    strReturn = defSignalPath & Trim(sndPath) & "." & defSignalExt
                Case "R"
                    strReturn = defCommercialPath & Trim(sndPath) & "." & defCommercialExt
                Case "V"
                    strReturn = defVoicePath & Trim(sndPath) & "." & defVoiceExt
                Case "M"
                    strReturn = defMp3Path & Trim(sndPath)
                Case "N"
                    strReturn = defExtVoicePath & "\" & Trim(sndPath) & "." & defExtVoiceExt
                Case Else
                    strReturn = String.Empty
            End Select

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, "Exception: ", ex)
            strReturn = String.Empty
        End Try

        Return strReturn
    End Function

    Public Function GetTotalPath(ByVal flgItem As String, ByVal playID As Long) As String
        Return getTotalPathBySoundPath(flgItem, get42SoundPath(flgItem, playID))
    End Function

    Public Function getTotalPathBySoundPath_Local(ByVal flgItem As String, ByVal sndPath As String) As String

        Dim l_fname As String = "getTotalPathBySoundPath_Local(): "
        Dim strReturn As String = String.Empty

        Try
            If defEnableLocalPlay = 1 Then
                Select Case flgItem
                    Case "D"
                        strReturn = defLocalPlayPath & "data-songs\" & Trim(sndPath) & "." & defSongExt
                    Case "S"
                        strReturn = defLocalPlayPath & "data-jingles\" & Trim(sndPath) & "." & defSignalExt
                    Case "R"
                        strReturn = defLocalPlayPath & "data-commercials\" & Trim(sndPath) & "." & defCommercialExt
                    Case "V"
                        strReturn = defLocalPlayPath & "data-voice\" & Trim(sndPath) & "." & defVoiceExt
                    Case "M"
                        strReturn = defLocalPlayPath & "data-mp3\" & Trim(sndPath)
                    Case Else
                        strReturn = String.Empty
                End Select

                If sFileExist2(strReturn) = True Then
                    Return strReturn
                End If
            End If

            strReturn = getTotalPathBySoundPath(flgItem, sndPath)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, "Exception: ", ex)
            strReturn = String.Empty
        End Try

        Return strReturn
    End Function

    Public Function GetTotalPath_Local(ByVal flgItem As String, ByVal playID As Long) As String
        Return getTotalPathBySoundPath_Local(flgItem, get42SoundPath(flgItem, playID))
    End Function

    Public Function extractIDFromTotalPath(selFlag As String, selPath As String) As Long

        Dim thisFile As String

        Try
            If selFlag = "M" Then
                Return 0
                Exit Function
            End If

            thisFile = GetFileNameFromPath(selPath)
            thisFile = Trim$(thisFile)
            thisFile = Replace$(thisFile, Right$(thisFile, 4), "")
            thisFile = Replace$(thisFile, selFlag, "")

            Return checkLongNumeric(thisFile)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "extractIDFromTotalPath: " & ex.ToString)
            Return 0
        End Try
    End Function


    'match strings and put them in array
    ' MS VBScript Regular Expressions required
    Public Function FindRegExp(ByVal myPattern As String, ByVal myString As String, ByVal replStart As String, ByVal replTerm As String) As String()
        'Create objects.
        Dim objRegExp As RegExp
        Dim objMatch As Match
        Dim colMatches As MatchCollection
        Dim RetStr(0) As String
        Dim i As Integer

        Try
            Erase RetStr

            ' Create a regular expression object.
            objRegExp = New RegExp

            'Set the pattern by using the Pattern property.
            objRegExp.Pattern = myPattern

            ' Set Case Insensitivity.
            objRegExp.IgnoreCase = True

            'Set global applicability.
            objRegExp.Global = True

            'Test whether the String can be compared.
            If (objRegExp.Test(myString) = True) Then

                'Get the matches.
                colMatches = objRegExp.Execute(myString)   ' Execute search.

                For Each objMatch In colMatches   ' Iterate Matches collection.
                    ReDim Preserve RetStr(i)
                    RetStr(i) = Trim$(Replace(Replace(objMatch.Value, replStart, ""), replTerm, ""))
                    i = i + 1
                Next 'objMatch.Value
            Else
                ReDim Preserve RetStr(1)
                RetStr(0) = "NO"
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "FindRegExp: " & ex.ToString)
            ReDim RetStr(0)
            Array.Clear(RetStr, 0, 0)
        End Try

        Return RetStr

    End Function
    'TODO - do we need this function at all as it does only convert a string to long
    Public Function IsValueNullLoadReserveSongs(ByVal strCurrentValue As String) As Long
        Dim l_returnValue As Long = 0
        strCurrentValue = ClearSapcesAtPlaylistTitle(strCurrentValue)

        Long.TryParse(strCurrentValue, l_returnValue)
        Return l_returnValue
    End Function

    Public Function LoadReserveSongs(ByVal selTargetRadio As String,
                                     ByVal selPlaylistDay As DateTime,
                                     Optional lstReservedSongs As ListBox = Nothing,
                                     Optional lstPlaylistOverfow As ListBox = Nothing,
                                     Optional IsGeneratingPlaylist As Boolean = False) As Boolean

        Dim l_returnValue As Boolean = False
        Dim file_name As String
        Dim tr As IO.StreamReader

        Try
            Application.Current.Dispatcher.Invoke(frmContent.clsOwnLayout.delClearItem, frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED)

            If lstReservedSongs.ItemsSource Is Nothing Then
                lstReservedSongs.ItemsSource = frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED
            End If

            file_name = defPlaylistPath & selTargetRadio & "\reserve\" & selTargetRadio & Format(selPlaylistDay, "yyMMdd") & ".res"

            If sFileExist2(file_name) = False Or IsGeneratingPlaylist Then
                initReservedClocks(lstReservedSongs)
                SaveDataReserveSongs("", selTargetRadio, selPlaylistDay)
                Return l_returnValue
            End If

            Application.Current.Dispatcher.Invoke(frmContent.clsOwnLayout.delClearItem, frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED)

            tr = New IO.StreamReader(file_name, System.Text.Encoding.Default)
            Dim strCollectionArray As List(Of String) = New List(Of String)
            Dim Counter As Integer = 0
            While (Not tr.EndOfStream)
                strCollectionArray.Add(tr.ReadLine.Replace("""", ""))

                strCollectionArray(Counter).Replace("""", "")
                Dim OneLine As String() = strCollectionArray(Counter).Split(",")

                If Counter > 1 Then
                    Dim LOCAL_OBJ As CLASS_PROPERTY_PLAYLIST_SERIALIZABLE = New CLASS_PROPERTY_PLAYLIST_SERIALIZABLE()
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Flag_01 = OneLine(1)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayTitle_02 = OneLine(2)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdLength_PlIntro_03 = OneLine(3)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdCategory_Pl_Length_04 = OneLine(4)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdFileMissing_PlPlayLength_05 = OneLine(5)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdS_PlPlayMode_06 = OneLine(6)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdRecord_PlClxItems_07 = OneLine(7)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdRdsTA_PlStatusOnAir_08 = OneLine(8)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EdClxGroup_Pl_StatusNext_09 = IsValueNullLoadReserveSongs(OneLine(9))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PLRecPic_10 = OneLine(10)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PLSwitchPic_11 = IsValueNullLoadReserveSongs(OneLine(11))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_MSLength_12 = IsValueNullLoadReserveSongs(OneLine(12))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_MsClx_13 = IsValueNullLoadReserveSongs(OneLine(13))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Fixed_14 = OneLine(14)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Else_15 = IsValueNullLoadReserveSongs(OneLine(15))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_NoFile_16 = OneLine(16)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Path_17 = OneLine(17)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Volume_18 = OneLine(18)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Category_19 = IsValueNullLoadReserveSongs(OneLine(19))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PerfID_20 = IsValueNullLoadReserveSongs(OneLine(20))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayLength_21 = IsValueNullLoadReserveSongs(OneLine(21))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_StartCue_22 = IsValueNullLoadReserveSongs(OneLine(22))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Loop1_23 = IsValueNullLoadReserveSongs(OneLine(23))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Intro1_24 = IsValueNullLoadReserveSongs(OneLine(24))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Intro2_25 = IsValueNullLoadReserveSongs(OneLine(25))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_NextStart_26 = IsValueNullLoadReserveSongs(OneLine(26))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Loop2_27 = IsValueNullLoadReserveSongs(OneLine(27))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_MscPlayTime_28 = IsValueNullLoadReserveSongs(OneLine(28))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_FadeIn_29 = IsValueNullLoadReserveSongs(OneLine(29))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_FadeOut_30 = IsValueNullLoadReserveSongs(OneLine(30))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayerTempStartCue_31 = IsValueNullLoadReserveSongs(OneLine(31))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayerTempPlaylength_32 = IsValueNullLoadReserveSongs(OneLine(32))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayerTempLength_33 = IsValueNullLoadReserveSongs(OneLine(33))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ID_34 = IsValueNullLoadReserveSongs(OneLine(34))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxItems_35 = OneLine(35)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxCompilation_36 = OneLine(36)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_TempPlayMS_37 = IsValueNullLoadReserveSongs(OneLine(37))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayMode_38 = OneLine(38)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PerfID2_39 = IsValueNullLoadReserveSongs(OneLine(39))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ArchCommand_40 = OneLine(40)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayerMissing_41 = OneLine(41)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_NewsStartCue_42 = IsValueNullLoadReserveSongs(OneLine(42))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_FadeOutCue_43 = IsValueNullLoadReserveSongs(OneLine(43))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_CLXUniqID_44 = IsValueNullLoadReserveSongs(OneLine(44))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SignalTitle_45 = OneLine(45)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SignalMsLength_46 = IsValueNullLoadReserveSongs(OneLine(46))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SignalTotalPath_47 = OneLine(47)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SignalPosition_48 = IsValueNullLoadReserveSongs(OneLine(48))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SignalVolume_49 = IsValueNullLoadReserveSongs(OneLine(49))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_DuckVolume_50 = Integer.Parse(IsValueNullLoadReserveSongs(OneLine(50)))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_StartMode_51 = OneLine(51)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EndMode_52 = OneLine(52)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxVolume_53 = Integer.Parse(IsValueNullLoadReserveSongs(OneLine(53)))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_UnderlayVolume_54 = Integer.Parse(IsValueNullLoadReserveSongs(OneLine(54)))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Duck_55 = Integer.Parse(IsValueNullLoadReserveSongs(OneLine(55)))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxGroupID_56 = IsValueNullLoadReserveSongs(OneLine(56))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_More_57 = OneLine(57)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_TotalLength_58 = IsValueNullLoadReserveSongs(OneLine(58))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_EndCue_59 = IsValueNullLoadReserveSongs(OneLine(59))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SampleStart_60 = IsValueNullLoadReserveSongs(OneLine(60))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SampleEnd_61 = IsValueNullLoadReserveSongs(OneLine(61))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_NextDuck_62 = IsValueNullLoadReserveSongs(OneLine(62))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_NextSignalDuck_63 = IsValueNullLoadReserveSongs(OneLine(63))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_Info_64 = OneLine(64)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SelStr_65 = OneLine(65)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SelHourItem_66 = OneLine(66)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_NewMediaGroup_67 = IsValueNullLoadReserveSongs(OneLine(67))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SignalGroup_68 = IsValueNullLoadReserveSongs(OneLine(68))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_HighCat_69 = CType(IsValueNullLoadReserveSongs(OneLine(69)), Byte)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_GlobalUniqID_70 = IsValueNullLoadReserveSongs(OneLine(70))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxDescription_71 = OneLine(71)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_MarkReadCommertials_72 = IsValueNullLoadReserveSongs(OneLine(72))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxBlocksGrouping_73 = IsValueNullLoadReserveSongs(OneLine(73))
                    LOCAL_OBJ.PROPERTY_PLAYLIST_ClxBlocksGroupName_74 = OneLine(74)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_LoopEnabled_75 = OneLine(75)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayListDay_76 = OneLine(76)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayListHour_77 = CType(IsValueNullLoadReserveSongs(OneLine(77)), Byte)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_PlayListOrder_78 = CType(IsValueNullLoadReserveSongs(OneLine(78)), Byte)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_DropInCommand_79 = OneLine(79)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SlideCommandX_80 = OneLine(80)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_SlideCommandY_81 = OneLine(81)
                    LOCAL_OBJ.PROPERTY_PLAYLIST_RealGlobalUniqID_82 = OneLine(82)

                    Application.Current.Dispatcher.Invoke(frmContent.clsOwnLayout.delAddItem, frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED, LOCAL_OBJ, True, 0)
                End If
                Counter += 1
            End While

            countReservedSongs()
            For I = 0 To frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED.Count - 1
                FormatRowPlayer_Reserved(I)
            Next

            '' set proper order
            setHoursOrder()

            calcAllTimes("inhour")

            FillPlaylistOverflow(lstPlaylistOverfow)

            'Added Gergő 2015.10.13
            tr.Close()

            'strCollection = tr.ReadToEnd
            'tr.Close()

            'If InStr(strCollection, "SYSTEM") = 0 Or Len(strCollection) = 0 Then
            '    initReservedClocks()
            '    'SaveDataReserveSongs("LoadReserveSongsPlayer, old format", selTargetRadio, selPlaylistDay)
            '    'SaveDataReserveSongsPlayer()
            '    'reserve songs old format, created now")
            '    Exit Function
            'End If

            'If Len(strCollection) = 0 Then
            '    initReservedClocks()
            '    'SaveDataReserveSongs("LoadReserveSongsPlayer, old format", selTargetRadio, selPlaylistDay)
            '    'SaveDataReserveSongsPlayer()
            '    'reserve songs old format, created now")
            '    Exit Function
            'End If

            'For Row = 1 To strRow
            '    Dim Column As Integer = 0
            '    While (Column < 83)

            '        Column += 1
            '    End While
            'Next

            'XmlText = clsCompressedString.decompressThisString(strCollection)

            'Dim sw As New System.IO.StringReader(XmlText)
            'Dim ser As New System.Xml.Serialization.XmlSerializer(GetType(ComponentModel.BindingList(Of CLASS_PROPERTY_PLAYLIST_SERIALIZABLE)))

            'frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED = ser.Deserialize(sw)

            'countReservedSongs()
            'For lRow = 0 ToGLOBAL_PLAYLIST_RESERVED.Count - 1
            '    FormatRowPlayer_Reserved(lRow)
            'Next
            l_returnValue = True
        Catch ex As Exception
            clsComLog.CW("LoadReserveSongs()", "ERR: " & ex.ToString, False, True, True)
            clsComLog.ErrorLogWrite("", "LoadReserveSongs: " & ex.ToString)
            l_returnValue = False
        Finally
            'Added Gergő 2015.10.13
            'tr.Close()
        End Try
        Return l_returnValue
    End Function

    Public Sub initReservedClocks(Optional lstReservedSongs As ListBox = Nothing)
        Dim I As Integer
        Try
            Application.Current.Dispatcher.Invoke(frmContent.clsOwnLayout.delClearItem, frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED)
            Dim counter As Integer = 0
            For I = 0 To 23
                Dim LOCAL_OBJ As CLASS_PROPERTY_PLAYLIST_SERIALIZABLE = New CLASS_PROPERTY_PLAYLIST_SERIALIZABLE()
                LOCAL_OBJ.PROPERTY_PLAYLIST_PlayTitle_02 = "" & Format(I, "00") & Application.Current.FindResource("com_exp_005")
                LOCAL_OBJ.PROPERTY_PLAYLIST_Fixed_14 = "SYSTEM"
                LOCAL_OBJ.PROPERTY_PLAYLIST_PlayListHour_77 = I
                LOCAL_OBJ.PROPERTY_PLAYLIST_Flag_01 = "I"

                If frmContent.clsOwnLayout.GLOBAL_PLAYLIST.Count > 0 Then
                    For value As Integer = counter To frmContent.clsOwnLayout.GLOBAL_PLAYLIST.Count - 1
                        ' Exit condition if the value is three.
                        If frmContent.clsOwnLayout.GLOBAL_PLAYLIST(value).PROPERTY_PLAYLIST_Flag_01 = "I" AndAlso frmContent.clsOwnLayout.GLOBAL_PLAYLIST(value).PROPERTY_PLAYLIST_Fixed_14 = "SYSTEM" AndAlso frmContent.clsOwnLayout.GLOBAL_PLAYLIST(value).PROPERTY_PLAYLIST_PlayListHour_77 = I Then
                            LOCAL_OBJ.PROPERTY_PLAYLIST_RealGlobalUniqID_82 = frmContent.clsOwnLayout.GLOBAL_PLAYLIST(value).PROPERTY_PLAYLIST_RealGlobalUniqID_82
                            LOCAL_OBJ.PROPERTY_PLAYLIST_PlayListDay_76 = frmContent.clsOwnLayout.GLOBAL_PLAYLIST(value).PROPERTY_PLAYLIST_PlayListDay_76
                            If LOCAL_OBJ.PROPERTY_PLAYLIST_RESERVED_ISCHECKED_BUTTON Then
                                LOCAL_OBJ.PROPERTY_PLAYLIST_RESERVED_SYTLE_BUTTON = CType(Application.Current.FindResource("ToggleButtonMenuActive2"), Style)
                            Else
                                LOCAL_OBJ.PROPERTY_PLAYLIST_RESERVED_SYTLE_BUTTON = CType(Application.Current.FindResource("ToggleButtonMenu"), Style)
                            End If
                            counter = value
                            Exit For
                        End If
                    Next
                End If
                'Dim crtTarget As CLASS_PROPERTY_PLAYLIST_SERIALIZABLE() = From x InGLOBAL_PLAYLIST_RESERVED Where x.PROPERTY_PLAYLIST_PlayTitle_02 = LOCAL_OBJ.PROPERTY_PLAYLIST_PlayTitle_02 Select x
                Application.Current.Dispatcher.Invoke(frmContent.clsOwnLayout.delAddItem, frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED, LOCAL_OBJ, True, 0)
            Next

            countReservedSongs()
            For I = 0 To 23
                FormatRowPlayer_Reserved(I)
            Next

            lstReservedSongs.ItemsSource = frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED
            lstReservedSongs.Items.Refresh()
        Catch ex As Exception
            clsComLog.CW("initReservedClocks()", "ERR: " & ex.ToString, False, True, True)
            clsComLog.ErrorLogWrite("", "initReservedClocks: " & ex.ToString)
        End Try
    End Sub

    Public GLOBAL_COLLECTION_PLAYLIST_OVERFLOW As New System.Collections.Generic.List(Of CLASS_PROPERTY_PLAYLIST_OVERFLOW)()
    Public Class CLASS_PROPERTY_PLAYLIST_OVERFLOW
        Public Property PROPERTY_LIST_OVERFLOW_CLOCK As Integer
        Public Property PROPERTY_LIST_OVERFLOW_TITLE As String
        Public Property PROPERTY_LIST_OVERFLOW_VALUE As String
        Public Property PROPERTY_LIST_OVERFLOW_BACKCOLOR As SolidColorBrush
        Public Property PROPERTY_LIST_OVERFLOW_SELECTED As Integer
        Public Property PROPERTY_LIST_OVERFLOW_CONTENT_BUTTON As String
        Public Property PROPERTY_LIST_OVERFLOW_STYLE As Style
    End Class




    Public Sub FillPlaylistOverflow(Optional lstPlaylistOverfow As ListBox = Nothing)

        Dim lRow As Integer
        Dim selClock As Integer
        Dim nextClockRow As Integer
        Dim selDifference As Long
        Dim selSign As String

        Try
            GLOBAL_COLLECTION_PLAYLIST_OVERFLOW.Clear()
            lstPlaylistOverfow.ItemsSource = ""

            If frmContent.clsOwnLayout.GLOBAL_PLAYLIST.Count = 0 Then Exit Sub

            For lRow = 0 To frmContent.clsOwnLayout.GLOBAL_PLAYLIST.Count - 1
                If frmContent.clsOwnLayout.GLOBAL_PLAYLIST(lRow).PROPERTY_PLAYLIST_Fixed_14 = "SYSTEM" Then
                    selClock = frmContent.clsOwnLayout.GLOBAL_PLAYLIST(lRow).PROPERTY_PLAYLIST_PlayListHour_77
                    If selClock < 24 Then
                        Dim LOCAL_OBJ As CLASS_PROPERTY_PLAYLIST_OVERFLOW = New CLASS_PROPERTY_PLAYLIST_OVERFLOW()

                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_TITLE = Format(selClock, "00") & Application.Current.FindResource("com_exp_005")
                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_CLOCK = selClock

                        nextClockRow = findNextClockRowScheduler(selClock)
                        selDifference = frmContent.clsOwnLayout.GLOBAL_PLAYLIST(nextClockRow).PROPERTY_PLAYLIST_NextDuck_62 'frmContent.clsOwnLayout.GLOBAL_PLAYLIST(nextClockRow).PROPERTY_PLAYLIST_EdCategory_Pl_Length_04    'frmContent.clsOwnLayout.GLOBAL_PLAYLIST(nextClockRow, 4)

                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_BACKCOLOR = frmContent.clsOwnLayout.clrColorRed
                        If Math.Abs(selDifference) < defToleranceTimeMS Then LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_BACKCOLOR = frmContent.clsOwnLayout.clrColorLightGreen
                        selSign = "-"
                        If selDifference < 0 Then selSign = "+"
                        If Math.Abs(selDifference) < defOverFlowMinTimeMS AndAlso Math.Abs(selDifference) > defToleranceTimeMS Then LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_BACKCOLOR = frmContent.clsOwnLayout.clrColorWhite
                        If selDifference > defMustFillTimeMS Then LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_BACKCOLOR = frmContent.clsOwnLayout.clrColorDarkOrange

                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_VALUE = selSign & " " & GetShortTime(Math.Abs(selDifference / 1000))
                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_SELECTED = 0
                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_CONTENT_BUTTON = "SELECT"
                        LOCAL_OBJ.PROPERTY_LIST_OVERFLOW_STYLE = CType(Application.Current.FindResource("ToggleButtonMenu"), Style)
                        GLOBAL_COLLECTION_PLAYLIST_OVERFLOW.Add(LOCAL_OBJ)
                        'GLOBAL_COLLECTION_LIST_RESERVESONGS(nextClockRow).PROPERTY_LIST_RESERVESONGS_OVERFLOWVALUE = selSign & " " & GetShortTime(Math.Abs(selDifference / 1000))
                    End If
                End If
            Next lRow

            lstPlaylistOverfow.ItemsSource = GLOBAL_COLLECTION_PLAYLIST_OVERFLOW
            lstPlaylistOverfow.Items.Refresh()

        Catch ex As Exception
            clsComLog.CW("FillPlaylistOverflow()", "ERR: " & ex.ToString, False, True, True)
            clsComLog.ErrorLogWrite("", "FillPlaylistOverflow: " & ex.ToString)
        End Try
    End Sub



    Public Sub SaveDataReserveSongs(ByVal callerIs As String, ByVal selTargetRadio As String, ByVal selPlaylistDay As DateTime)

        Dim file_name As String
        Try

            'Dim sw As New System.IO.StringWriter
            ''Dim ser As New System.Xml.Serialization.XmlSerializer(GetType(ComponentModel.BindingList(Of CLASS_PROPERTY_PLAYLIST_SERIALIZABLE)))
            'Dim ser As New System.Xml.Serialization.XmlSerializer(GetType(ComponentModel.BindingList(Of CLASS_PROPERTY_PLAYLIST_SERIALIZABLE)))
            ''For Each item InGLOBAL_PLAYLIST_RESERVED
            ''    item.PROPERTY_PLAYLIST_FLAG_BACKCOLOR = 
            ''Next()

            'ser.Serialize(sw,GLOBAL_PLAYLIST_RESERVED)

            'strCollection = clsCompressedString.compressThisString(sw.ToString)

            ''dir exist kell ide

            'file_name = defPlaylistPath & selTargetRadio & selTargetRadio & "\reserve\" & selTargetRadio & Format(selPlaylistDay, "yyMMdd") & ".newres"

            'If sFileExist2(file_name) = True Then
            '    'removeFileAttr(file_name)
            '    Kill(file_name)
            'End If

            'Using tr As New IO.StreamWriter(file_name)
            '    tr.Write(strCollection)
            'End Using

            Dim sbReservedSongs As New Text.StringBuilder

            sbReservedSongs.AppendLine(frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED.Count & ",82")
            sbReservedSongs.AppendLine(AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("Tartalék dalok") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & "," & AddQuoteToString("") & ",")

            For Each objItem In frmContent.clsOwnLayout.GLOBAL_PLAYLIST_RESERVED
                sbReservedSongs.AppendLine(AddQuoteToString("") & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Flag_01) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayTitle_02) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdLength_PlIntro_03) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdCategory_Pl_Length_04) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdFileMissing_PlPlayLength_05) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdS_PlPlayMode_06) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdRecord_PlClxItems_07) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdRdsTA_PlStatusOnAir_08) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EdClxGroup_Pl_StatusNext_09) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PLRecPic_10) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PLSwitchPic_11) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_MSLength_12) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_MsClx_13) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Fixed_14) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Else_15) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_NoFile_16) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Path_17) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Volume_18) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Category_19) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PerfID_20) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayLength_21) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_StartCue_22) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Loop1_23) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Intro1_24) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Intro2_25) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_NextStart_26) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Loop2_27) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_MscPlayTime_28) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_FadeIn_29) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_FadeOut_30) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayerTempStartCue_31) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayerTempPlaylength_32) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayerTempLength_33) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ID_34) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxItems_35) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxCompilation_36) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_TempPlayMS_37) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayMode_38) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PerfID2_39) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ArchCommand_40) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayerMissing_41) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_NewsStartCue_42) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_FadeOutCue_43) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_CLXUniqID_44) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SignalTitle_45) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SignalMsLength_46) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SignalTotalPath_47) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SignalPosition_48) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SignalVolume_49) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_DuckVolume_50) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_StartMode_51) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EndMode_52) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxVolume_53) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_UnderlayVolume_54) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Duck_55) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxGroupID_56) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_More_57) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_TotalLength_58) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_EndCue_59) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SampleStart_60) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SampleEnd_61) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_NextDuck_62) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_NextSignalDuck_63) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_Info_64) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SelStr_65) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SelHourItem_66) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_NewMediaGroup_67) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SignalGroup_68) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_HighCat_69) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_GlobalUniqID_70) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxDescription_71) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_MarkReadCommertials_72) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxBlocksGrouping_73) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_ClxBlocksGroupName_74) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_LoopEnabled_75) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayListDay_76) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayListHour_77) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_PlayListOrder_78) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_DropInCommand_79) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SlideCommandX_80) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_SlideCommandY_81) & "," & AddQuoteToString(objItem.PROPERTY_PLAYLIST_RealGlobalUniqID_82) & ",")
            Next

            file_name = defPlaylistPath & selTargetRadio & "\reserve\" & selTargetRadio & Format(selPlaylistDay, "yyMMdd") & ".res"
            'Added Gergő 2016.03.03. SIriusban volt hiba, mert kiszedte az első \ jelet
            If defCommonPath(0) = "\" AndAlso defCommonPath(1) = "\" Then
            Else
                file_name = file_name.Replace("\\", "\")
            End If

            If sFileExist2(file_name) = True Then
                'removeFileAttr(file_name)
                'Kill(file_name)
                'Added Gergő 2015.10.13.
                If Not IsFileLockedForCopy2(file_name) Then
                    Kill(file_name)
                End If
            End If

            If String.IsNullOrWhiteSpace(selTargetRadio) = False Then
                IO.Directory.CreateDirectory(Path.GetDirectoryName(file_name))
                Using tr As New IO.StreamWriter(file_name, False, System.Text.Encoding.Default)
                    tr.Write(sbReservedSongs)
                    tr.Close()
                End Using
            End If
        Catch ex As Exception
            clsComLog.CW("SaveDataReserveSongs()", "ERR: " & ex.ToString, False, True, True)
            clsComLog.ErrorLogWrite("", "SaveDataReserveSongs: " & callerIs & " " & ex.ToString)
        Finally
            FileClose()
        End Try
    End Sub

    Private Function AddQuoteToString(ByVal strCurrent)
        Return """" & strCurrent & """"
    End Function

End Module

Module modComPriority

End Module

Module modDataGridFiles
    'Private Sub SaveGridDataInFile(ByRef fName As String)
    '    'create a new stream(file) writer based on supplied path
    '    Dim fw As New IO.StreamWriter(fName)
    '    'write a section for columns collection
    '    fw.WriteLine("[column]")
    '    for each column, write the column name within a line
    '        For x As Short = 0 To DataGridView1.Columns.Count - 1

    '            fw.WriteLine(DataGridView1.Columns.Item(x).HeaderText)
    '        Next
    '        'write a section for rows collection
    '        fw.WriteLine("[row]")
    '        'row controller
    '        For x As Short = 0 To DataGridView1.Rows.Count - 2
    '            'for each cell, write the cellvalue followed by a comma
    '            For y As Short = 0 To DataGridView1.Columns.Count - 1
    '                fw.Write(DataGridView1.Rows.Item(x).Cells(y).Value + ",")
    '            Next
    '            'ends the line
    '            fw.WriteLine()
    '        Next
    '        'close the file writer
    '        fw.Close()
    'End Sub

    ''this function is to read the file
    'Private Sub readfiletodatagrid(ByRef fname As String)
    '    'create a new stream(file) reader based on supplied path
    '    Dim fr As New IO.StreamReader(fname)
    '    'declare few variable to hold position, index, and etc.
    '    Dim col As Boolean, row As Boolean, colcount As Integer = 0
    '    Dim currRow As Integer = 0
    '    While fr.EndOfStream = False
    '        'get the value of each line
    '        Dim instring = fr.ReadLine
    '        If instring = "[column]" Then
    '            'sets the column controller if in columns section
    '            col = True
    '            row = False
    '            instring = fr.ReadLine
    '        ElseIf instring = "[row]" Then
    '            'sets the row controller if in columns section
    '            row = True
    '            col = False
    '            instring = fr.ReadLine
    '        End If

    '        'adds each column inside a datagridview
    '        If col = True Then
    '            DataGridView1.Columns.Add(instring, instring)
    '            colcount += 1
    '        End If

    '        'section to get each cell's data
    '        Dim tempString As String = "", currcell As Integer = 0

    '        If row = True Then
    '            DataGridView1.Rows.Add()
    '            For Each c As Char In instring
    '                If c = "," Then
    '                    DataGridView1.Rows(currRow).Cells(currcell).Value = tempString
    '                    currcell += 1
    '                    tempString = ""
    '                Else
    '                    tempString += c.ToString
    '                End If
    '            Next
    '            currRow += 1
    '        End If
    '    End While
    'End Sub
End Module

Module modComEmail
    Public Sub sendEmail(ByVal emSenderEmail As String, ByVal emSenderPassword As String, ByVal emRecipient As String, ByVal emSubject As String, ByVal emBody As String)
        Dim Mail As New MailMessage
        Dim SMTP As New SmtpClient("smtp.gmail.com")

        Try
            With Mail
                .Subject = emSubject
                .To.Add(emRecipient)
                .From = New MailAddress(emSenderEmail)
                .Body = emBody
            End With

            With SMTP
                .EnableSsl = True
                .Credentials = New System.Net.NetworkCredential(emSenderEmail, emSenderPassword)
                .Port = "587"
                .Send(Mail)
            End With
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "sendEmail: " & ex.ToString)
        End Try
    End Sub

    Public Sub sendEmailNotificationGmail(ByVal emRecipient As String, ByVal emSubject As String, ByVal emBody As String)
        Dim Mail As New MailMessage
        Dim SMTP As New SmtpClient("smtp.gmail.com")

        Try
            With Mail
                .Subject = emSubject
                .To.Add(emRecipient)
                .From = New MailAddress("42NET Notification Center <42netnc@gmail.com>")
                .Body = emBody
            End With

            With SMTP
                .EnableSsl = True
                .Credentials = New System.Net.NetworkCredential("42netnc@gmail.com", "notificationnotification")
                .Port = "587"
                .Send(Mail)
            End With
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "sendEmailNotificationGmail: " & ex.ToString)
        End Try
    End Sub



    Public Function OurCertificateValidation(s As Object, certificate As X509Certificate, chain As X509Chain, sslPolicyErrors As SslPolicyErrors) As Boolean
        Return True
    End Function



End Module

Module modComDebug

    Private m_DebugWindowForm As frmDebugWindow

    Public Function isAppInIdeMode() As Boolean
        Try
            If Diagnostics.Debugger.IsAttached = True Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "isAppInIdeMode: " & ex.ToString)
            Return False
        End Try
    End Function

    Public ReadOnly Property DebugWindowForm() As frmDebugWindow
        Get
            If IsNothing(m_DebugWindowForm) Then m_DebugWindowForm = New frmDebugWindow
            Return m_DebugWindowForm
        End Get
    End Property

    Public Sub writeDebugLog(ByVal selText As String)
        Try
            If isAppInIdeMode() = False Then Exit Sub

            With m_DebugWindowForm.txtLog
                If Len(.Text) > 30000 Then .Text = ""
                .Text = .Text & selText & vbNewLine
                .SelectionStart = Len(.Text)
            End With
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "writeDebugLog: " & ex.ToString())
        End Try
    End Sub
End Module



Module modComResolution



End Module
