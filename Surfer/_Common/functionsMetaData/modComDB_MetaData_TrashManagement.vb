Option Strict Off
Option Explicit On
Module modComDB_MetaData_TrashManagement
	
    '    Public Sub manageTrashNow(ByRef selFlagOrAll As String, ByRef selForm As System.Windows.Forms.Form, ByVal trashMode As String, ByVal mainCaption As AIFCmp1.asxPanel, ByVal selCaption As AIFCmp1.asxPanel, ByVal pgbComponent As ProgressBar)
    '        On Error GoTo ErrorHandler

    '        Dim lngTodayDay As Integer

    '        Dim querySongs As String
    '        Dim queryJingles As String
    '        Dim queryVoices As String

    '        lngTodayDay = NormalToUnix(FormatDateTime(Today, DateFormat.ShortDate) & " 00:00:00", "manageTrashNow")
    '        querySongs = "SELECT " & def_00_DataID & ", " & def_00_Title & " FROM " & defTblSong & " WHERE " & def_00_DayOfDeletion & " < " & lngTodayDay
    '        queryJingles = "SELECT " & def_00_ID & ", " & def_00_Title & " FROM " & defTblJingle & " WHERE " & def_00_DayOfDeletion & " < " & lngTodayDay
    '        queryVoices = "SELECT " & def_00_ID & ", " & def_00_Title & " FROM " & defTblVoice & " WHERE " & def_00_DayOfDeletion & " < " & lngTodayDay

    '        Select Case selFlagOrAll
    '            Case "D"
    '                manageTrashSelectedFlag(selForm, "D", querySongs, trashMode, mainCaption, selCaption, pgbComponent)
    '            Case "S"
    '                manageTrashSelectedFlag(selForm, "S", queryJingles, trashMode, mainCaption, selCaption, pgbComponent)
    '            Case "V"
    '                manageTrashSelectedFlag(selForm, "V", queryVoices, trashMode, mainCaption, selCaption, pgbComponent)
    '            Case Else
    '                manageTrashSelectedFlag(selForm, "D", querySongs, trashMode, mainCaption, selCaption, pgbComponent)
    '                manageTrashSelectedFlag(selForm, "S", queryJingles, trashMode, mainCaption, selCaption, pgbComponent)
    '                manageTrashSelectedFlag(selForm, "V", queryVoices, trashMode, mainCaption, selCaption, pgbComponent)
    '        End Select


    'ExitFromSub:
    '        Exit Sub
    'ErrorHandler:
    '        Call ErrorLogWrite("ERR", "manageTrashNow: " & Err.Description & " " & Erl())
    '        Resume ExitFromSub
    '    End Sub

    '    Private Sub manageTrashSelectedFlag(ByRef selForm As System.Windows.Forms.Form, ByRef selFlag As String, ByRef selQuery As String, ByVal trashMode As String, ByVal mainCaption As AIFCmp1.asxPanel, ByVal selCaption As AIFCmp1.asxPanel, ByVal pgbComponent As ProgressBar)
    '        On Error GoTo ErrorHandler

    '        Dim rs As ADODB.Recordset

    '        Dim where As Integer

    '        ' check frm42NETDatabase.conSQLSongs
    '        If checkSQLDatabase("songs") = False Then
    '            'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '            rs = Nothing
    '            Exit Sub
    '        End If

    '        rs = New ADODB.Recordset
    '        rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient

    '        rs.Open(selQuery, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

    '        With selForm
    '            'UPGRADE_ISSUE: Control fraMainProgressbar could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '            .fraMainProgressbar.Visible = True
    '            'UPGRADE_ISSUE: Control fraMainProgressbar could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '            .fraMainProgressbar.ZOrder(0)
    '            mainCaption.Text = "Trash kezelés"
    '        End With

    '        With selForm
    '            With pgbComponent
    '                .Minimum = 0
    '                .Value = 0
    '                .Maximum = rs.RecordCount + 1
    '            End With

    '            If Not rs.EOF Then rs.MoveFirst()
    '            Do While Not rs.EOF
    '                selCaption.Text = rs.Fields(1).Value
    '                pgbComponent.Value = where
    '                System.Windows.Forms.Application.DoEvents()

    '                sendSelectedSoundsToTrash(trashMode, selFlag, rs.Fields(0).Value)
    '                where = where + 1

    '                rs.MoveNext()
    '            Loop

    '            'UPGRADE_ISSUE: Control pgbMainProgressBar could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '            .pgbMainProgressBar.Visible = False
    '        End With

    '        rs.Close()
    '        'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '        rs = Nothing

    'ExitFromSub:
    '        Exit Sub
    'ErrorHandler:
    '        'UPGRADE_ISSUE: Control fraMainProgressbar could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '        selForm.fraMainProgressbar.Visible = False
    '        Call ErrorLogWrite("ERR", "manageTrashSelectedFlag: " & Err.Description & " " & Erl())
    '        'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '        rs = Nothing
    '        CloseConnection("songs", False)
    '        Resume ExitFromSub
    '    End Sub
End Module