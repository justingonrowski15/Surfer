Attribute VB_Name = "modComDB_MetaData_TrashManagement"
Option Explicit

Public Sub manageTrashNow(selFlagOrAll As String, selForm As Form, ByVal trashMode As String, _
                          ByVal mainCaption As asxPanel, ByVal selCaption As asxPanel, ByVal pgbComponent As ccrpProgressBar)
On Error GoTo ErrorHandler
    
    Dim lngTodayDay As Long
    
    Dim querySongs As String
    Dim queryJingles As String
    Dim queryVoices As String
    
    lngTodayDay = NormalToUnix(FormatDateTime(Date, vbShortDate) & " 00:00:00", "manageTrashNow")
    querySongs = "SELECT " & def_00_DataID & ", " & def_00_Title & " FROM " & defTblSong & " WHERE " & def_00_DayOfDeletion & " < " & lngTodayDay
    queryJingles = "SELECT " & def_00_ID & ", " & def_00_Title & " FROM " & defTblJingle & " WHERE " & def_00_DayOfDeletion & " < " & lngTodayDay
    queryVoices = "SELECT " & def_00_ID & ", " & def_00_Title & " FROM " & defTblVoice & " WHERE " & def_00_DayOfDeletion & " < " & lngTodayDay
    
    Select Case selFlagOrAll
        Case "D"
            manageTrashSelectedFlag selForm, "D", querySongs, trashMode, mainCaption, selCaption, pgbComponent
        Case "S"
            manageTrashSelectedFlag selForm, "S", queryJingles, trashMode, mainCaption, selCaption, pgbComponent
        Case "V"
            manageTrashSelectedFlag selForm, "V", queryVoices, trashMode, mainCaption, selCaption, pgbComponent
        Case Else
            manageTrashSelectedFlag selForm, "D", querySongs, trashMode, mainCaption, selCaption, pgbComponent
            manageTrashSelectedFlag selForm, "S", queryJingles, trashMode, mainCaption, selCaption, pgbComponent
            manageTrashSelectedFlag selForm, "V", queryVoices, trashMode, mainCaption, selCaption, pgbComponent
    End Select
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "manageTrashNow: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub manageTrashSelectedFlag(selForm As Form, selFlag As String, selQuery As String, ByVal trashMode As String, _
                                    ByVal mainCaption As asxPanel, ByVal selCaption As asxPanel, ByVal pgbComponent As ccrpProgressBar)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    Dim where As Long
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    
    rs.Open selQuery, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    With selForm
        .fraMainProgressbar.Visible = True
        .fraMainProgressbar.ZOrder 0
        mainCaption.Caption = "Trash kezelés"
    End With
        
    With selForm
        With pgbComponent
            .min = 0
            .value = 0
            .max = rs.RecordCount + 1
        End With
     
        If Not rs.EOF Then rs.MoveFirst
        Do While Not rs.EOF
            selCaption.Caption = rs(1)
            pgbComponent.value = where
            DoEvents
            
            sendSelectedSoundsToTrash trashMode, selFlag, rs(0)
            where = where + 1
            
            rs.MoveNext
        Loop
        
        .pgbMainProgressBar.Visible = False
    End With
    
    rs.close
    Set rs = Nothing
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    selForm.fraMainProgressbar.Visible = False
    Call ErrorLogWrite("ERR", "manageTrashSelectedFlag: " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
    Resume ExitFromSub
End Sub
