Public Class frmDebugWindow
    Private Sub txtNotice_Validated(ByVal sender As Object, ByVal e As System.EventArgs) Handles txtNotice.Validated
        Dim strContents As String

        Try
            strContents = Trim(txtNotice.Text)
            If Len(strContents) = 0 Then Exit Sub
            Call clsComIni.sWriteINIPath("ADMIN", "NOTICE", txtNotice.Text, "C:\admin_notice.txt")
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "txtNotice_Validated: " & ex.ToString())
        End Try
    End Sub

    Private Sub txtLog_DoubleClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles txtLog.DoubleClick
        Try
            txtLog.Text = ""
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "txtLog_DoubleClick: " & ex.ToString())
        End Try
    End Sub


    Public Function IsOnScreen(ByVal form As Global.System.Windows.Forms.Form) As Boolean
        Dim screens() As System.Windows.Forms.Screen = System.Windows.Forms.Screen.AllScreens

        Try

            'For Each scrn As System.Windows.Forms.Screen In screens
            '    'Dim formRectangle As Rectangle = New Rectangle(form.Left, form.Top, form.Width, form.Height)

            '    Debug.Print("" & scrn.WorkingArea.Width & " " & scrn.WorkingArea.Height)

            '    'If scrn.WorkingArea.Contains(formRectangle) Then
            '    '    Return True
            '    'End If
            'Next

            ' Return False

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "IsOnScreen: " & ex.ToString())
        End Try
    End Function

    Public Sub getMonitorSizes()



        'Dim Screens() As System.Windows.Forms.Screen
        'Screens = System.Windows.Forms.Screen.AllScreens

        'For Each s As System.Windows.Forms.Screen In Screens
        '    Debug.Print(s.DeviceName)

        'Next

        'Debug.Print(System.Windows.Forms.SystemInformation.MonitorCount)

    End Sub


    'Private Sub btnOpacity_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    Try
    '        With btnOpacity
    '            If .Tag <> "translucent" Then
    '                Me.Opacity = 60
    '                .Tag = "translucent"
    '            Else
    '                Me.Opacity = 100
    '                .Tag = ""
    '            End If
    '        End With
    '    Catch ex As Exception
    '        clsComLog.ErrorLogWrite("", "btnOpacity_Click: " & ex.ToString())
    '    End Try
    'End Sub


    Public Sub New()

        ' This call is required by the designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

    End Sub

    'Private Sub InitializeComponent()
    '    Me.SuspendLayout()
    '    '
    '    'frmDebugWindow
    '    '
    '    Me.ClientSize = New System.Drawing.Size(10, 10)
    '    Me.ControlBox = False
    '    Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None
    '    Me.MaximizeBox = False
    '    Me.MinimizeBox = False
    '    Me.Name = "frmDebugWindow"
    '    Me.ResumeLayout(False)

    'End Sub
End Class