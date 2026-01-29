Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Runtime.Serialization.Formatters.Binary
Imports System.Runtime.InteropServices
Imports System.Diagnostics



'usage
'Dim mh As New MessageHelper()
'mh.SendBrowserText("PlayerReceiver" + TARGET_PLAYER_WINDOW, "TRANSFER_fds_" + btnCommands(cboChCmdActive(j).SelectedIndex).ToString())

Public Class clsMessageHelper
    Private WM_SETTEXT As Integer = &HC

    <DllImport("User32.dll")> _
    Private Shared Function RegisterWindowMessage(ByVal lpString As String) As Integer
    End Function

    <DllImport("User32.dll", EntryPoint:="FindWindow")> _
    Public Shared Function FindWindow(ByVal lpClassName As [String], ByVal lpWindowName As [String]) As Int32
    End Function

    <DllImport("user32.dll", SetLastError:=True, CharSet:=CharSet.Auto)> _
    Public Shared Function FindWindowEx(ByVal parentHandle As IntPtr, ByVal childAfter As IntPtr, ByVal lclassName As String, ByVal windowTitle As String) As IntPtr
    End Function

    'For use with WM_COPYDATA and COPYDATASTRUCT
    <DllImport("User32.dll", EntryPoint:="SendMessage")> _
    Public Shared Function SendMessage(ByVal hWnd As IntPtr, ByVal Msg As Integer, ByVal wParam As Integer, ByVal lParam As IntPtr) As Integer
    End Function

    'For use with WM_COPYDATA and COPYDATASTRUCT
    <DllImport("User32.dll", EntryPoint:="PostMessage")> _
    Public Shared Function PostMessage(ByVal hWnd As Integer, ByVal Msg As Integer, ByVal wParam As Integer, ByRef lParam As COPYDATASTRUCT) As Integer
    End Function

    <DllImport("User32.dll", EntryPoint:="SendMessage")> _
    Public Shared Function SendMessage(ByVal hWnd As Integer, ByVal Msg As Integer, ByVal wParam As Integer, ByVal lParam As Integer) As Integer
    End Function

    <DllImport("User32.dll", EntryPoint:="SendMessageTimeout")> _
    Public Shared Function SendMessageTimeout(ByVal hwnd As Integer, ByVal Msg As Integer, ByVal wParam As Long, lParam As Integer, ByVal fuFlags As Integer, ByVal uTimeout As Integer, lpdwResult As Integer) As Long
    End Function

    <DllImport("User32.dll", EntryPoint:="PostMessage")> _
    Public Shared Function PostMessage(ByVal hWnd As Integer, ByVal Msg As Integer, ByVal wParam As Integer, ByVal lParam As Integer) As Integer
    End Function

    <DllImport("User32.dll", EntryPoint:="SetForegroundWindow")> _
    Public Shared Function SetForegroundWindow(ByVal hWnd As Integer) As Boolean
    End Function

    Public Const WM_USER As Integer = &H400
    Public Const WM_COPYDATA As Integer = &H4A

    'Used for WM_COPYDATA for string messages
    Public Structure COPYDATASTRUCT
        Public dwData As IntPtr
        Public cbData As Integer
        <MarshalAs(UnmanagedType.LPStr)> _
        Public lpData As String
    End Structure

    Public Function bringAppToFront(ByVal hWnd As Integer) As Boolean
        Return SetForegroundWindow(hWnd)
    End Function

    Public Function sendWindowsMessage(ByVal hWnd As Integer, ByVal Msg As Integer, ByVal wParam As Integer, ByVal lParam As Integer) As Integer
        Dim result As Integer = 0
        If hWnd > 0 Then
            result = SendMessage(hWnd, Msg, wParam, lParam)
        End If

        Return result
    End Function

    Public Function getWindowId(ByVal className As String, ByVal windowName As String) As Integer
        Return FindWindow(className, windowName)
    End Function

    Public Function fGetTextBoxHandle(ByVal sWindowTitle As String) As Integer
        Dim lHandle As Integer = FindWindow(Nothing, sWindowTitle)
        Dim x As Integer = 0
        If lHandle > 0 Then
        End If
        Return x
    End Function

    Public Function SendBrowserText(ByVal thisWindowCaption As String, ByVal commandString As String, Optional ByVal callerIs As String = "") As Boolean
        Dim lpszClass As String = thisWindowCaption

        Dim ParenthWnd As IntPtr = IntPtr.Zero
        Dim z As IntPtr = IntPtr.Zero

        'Debug.Print("SendBrowserText " & thisWindowCaption)

        Try
            ParenthWnd = FindWindowEx(ParenthWnd, z, Nothing, thisWindowCaption)

            Dim hWnd As IntPtr = FindWindowEx(ParenthWnd, z, Nothing, Nothing)
            If Not hWnd.Equals(IntPtr.Zero) Then
                Dim ss As IntPtr = Marshal.StringToHGlobalAnsi(commandString)
                '                System.Windows.Forms.MessageBox.Show(thisWindowCaption+" => "+commandString);
                SendMessage(hWnd, WM_SETTEXT, 0, ss)
                '                System.Windows.Forms.MessageBox.Show("cannot send message");
                Return True
            Else
                Return False
                Debug.Print("can't send message") ' tolog!!!
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "SendBrowserText: " & callerIs & " " & ex.ToString)
            Return False
        End Try
    End Function


    Public Function CheckIfRunning(ByVal selProcessName As String) As Boolean
        Dim p() As Process

        Try
            p = Process.GetProcessesByName(selProcessName)
            If p.Count > 0 Then
                ' Process is running
                Return True
            Else
                ' Process is not running
                Return False
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "CheckIfRunning: " & ex.ToString)
            Return False
        End Try
    End Function

End Class

