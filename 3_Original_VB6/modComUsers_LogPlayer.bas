Attribute VB_Name = "modComUsers_LogPlayer"
Option Explicit

Private Type logItem
    exactTime As String * 8
    channel As Integer
    playTime As String * 8
    flag As String * 1
    action As String * 8
    PlayItem As String * 100
    L1 As Double
    NextStartTime As Double                ' next start
    PlayTimeMSC As Long
    PlayTimeMSCEnd As Long
    Difference As Long
    logString As String * 100
    archiveTime As Long
    archAutomation As String * 1
End Type

Public Sub LogReadAll(ByVal isEditor As Integer, ByVal grid As MSHFlexGrid, pgbComponent As ccrpProgressBar, _
                     ByVal targetRadio As String, ByVal playlistTime As String, logType As String)
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim file_name_copy As String
    Dim fnum As Long
    Dim fHossz As Long
    Dim where As Integer
    Dim i As Integer
    Dim logSor As logItem
    
    Dim actionIs As String
    Dim flagIs As String
    Dim channelIs As Integer
    Dim doNotFill As Boolean
    
    If isEditor = 0 Then
        file_name = defLogPath & targetRadio & "\" & targetRadio & Format(playlistTime, "yyMMdd") & ".log"
    Else
        file_name = getAppLogPath_Player(targetRadio, playlistTime, "player_editor") & targetRadio & Format(playlistTime, "yyMMdd") & ".log"
    End If
    
    'Debug.Print file_name
     
    If sFileExist(file_name) = False Then
        Exit Sub
    End If
    
    file_name_copy = defLocalTMPPath & "tmplog.tmp"
    
    Call CopyFast(file_name, file_name_copy, pgbComponent)
        
    With grid
        .Redraw = False
        
        where = 1
        i = 1
        
        fnum = FreeFile
        Open file_name For Random As #fnum Len = Len(logSor)
        
        fHossz = LOF(fnum) \ Len(logSor)
        pgbComponent.value = 0
        pgbComponent.max = fHossz + 1
        pgbComponent.Visible = True
        
        'frmLog.logIsReading = True
        
        
        Do While Not EOF(fnum)
            pgbComponent.value = i
            DoEvents
            Get #fnum, i, logSor
            
            actionIs = Trim$(logSor.action)
            channelIs = logSor.channel
            flagIs = Trim(logSor.flag)
            
            If logType = "basic" And flagIs = "-" Then
                doNotFill = True
            Else
                doNotFill = False
            End If
            
            If doNotFill = False Then
                .AddItem "", where
                .TextMatrix(where, 0) = Trim(logSor.exactTime)
                If logSor.channel > 0 Then .TextMatrix(where, 1) = logSor.channel
                .TextMatrix(where, 2) = Trim(logSor.playTime)
                .TextMatrix(where, 3) = Trim(logSor.flag)
                .TextMatrix(where, 4) = actionIs
                .TextMatrix(where, 5) = Replace(Trim(logSor.PlayItem), vbNewLine, " - ")
                .TextMatrix(where, 6) = logSor.PlayTimeMSC
                .TextMatrix(where, 7) = logSor.PlayTimeMSCEnd
                .TextMatrix(where, 8) = logSor.NextStartTime
                      
                If logSor.Difference > 0 Then
                    .TextMatrix(where, 9) = GetTimeWithMS(logSor.Difference)
                Else
                    .TextMatrix(where, 9) = ""
                End If
                
                 'left(Str(logSor.L1), 6)
                .TextMatrix(where, 10) = "" 'left(Str(logSor.L2), 6)
                .TextMatrix(where, 11) = ""
                .TextMatrix(where, 12) = Trim(logSor.logString)
                .TextMatrix(where, 13) = logSor.archiveTime
                .TextMatrix(where, 14) = Trim(logSor.archAutomation)
                
                Call RowLogFormat(grid, logSor.flag, where)
                
                where = where + 1
            End If
            i = i + 1
        Loop
        
        Close #fnum
        
        .Redraw = True
        
'        If frmLog.flxPlayLog.Rows > 3 Then
'            frmLog.cboLogEvent.Enabled = True
'            frmLog.cmdShowNow.Enabled = True
'        Else
'            frmLog.cboLogEvent.Enabled = False
'            frmLog.cmdShowNow.Enabled = False
'        End If
        
        pgbComponent.Visible = False
        'frmLog.logIsReading = False
    End With

Exit Sub
ErrorHandler:
    Close #fnum
    grid.Redraw = True
    'frmLog.logIsReading = False
    Call ErrorLogWrite("ERR", "Options LogReadAll: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub RowLogFormat(ByVal grid As MSHFlexGrid, actlist As String, wRow As Integer)
On Error GoTo ErrorHandler
   
   With grid
        ' exactTime col
        .row = wRow
        .Col = 0
        .CellFontSize = 8
        '.CellFontBold = True
        .CellAlignment = flexAlignCenterCenter
        
        ' track col
        .Col = 1
        
        If actlist <> "P" Then
            .CellBackColor = vbYellow
        Else
            .CellBackColor = &HC0E0FF
        End If
        
        .CellForeColor = vbBlack
        .CellFontBold = True
        .CellAlignment = flexAlignCenterCenter
        
        ' playtime col
        .Col = 2
        .CellAlignment = flexAlignCenterCenter
        
        ' flag col
        .Col = 3
        
        Select Case actlist
        Case "D"
            .CellBackColor = vbRed
            .CellForeColor = vbWhite
        Case "S"
            .CellBackColor = vbYellow
            .CellForeColor = vbBlack
        Case "s"
            .CellBackColor = vbYellow
            .CellForeColor = vbBlack
        Case "P"
            .CellBackColor = &HC0E0FF
            .CellForeColor = vbBlack
        Case "M"
            .CellBackColor = 16744448 'vbBlue
            .CellForeColor = vbWhite
        Case "C"
            .CellBackColor = vbYellow
            .CellForeColor = vbBlack
        Case "V"
            .CellBackColor = vbGreen
            .CellForeColor = vbBlack
        Case "I"
            .CellBackColor = vbBlue
            .CellForeColor = vbWhite
        Case "!"
            .CellBackColor = vbRed
            .CellForeColor = vbBlack
        Case "-"
            .CellBackColor = &H808080
            .CellForeColor = vbBlack
        End Select
        
        .CellFontSize = 9
        .CellFontBold = True
        .CellAlignment = flexAlignCenterCenter
        
        ' action col
        .Col = 1
        .CellFontSize = 8
        .CellAlignment = flexAlignCenterCenter
        
        ' action col
        .Col = 4
        .CellFontSize = 8
        .CellAlignment = flexAlignCenterCenter
        
        ' title col
        .Col = 5
        .CellFontSize = 9
        .CellFontBold = True
        .CellAlignment = flexAlignLeftCenter
        
        ' title col
        .Col = 6
        .CellFontSize = 7
        .CellAlignment = flexAlignLeftCenter
        
        ' title col
        .Col = 7
        .CellFontSize = 7
        .CellAlignment = flexAlignLeftCenter
        
        ' playtime in ms
        .Col = 9
        .CellFontSize = 9
        .CellAlignment = flexAlignLeftCenter
        
        .Col = 11
        If Len(.TextMatrix(wRow, 12)) > 0 Then
            .CellBackColor = &HC0FFC0
            .CellForeColor = vbWhite
        End If
        
        .Col = 14
        If Len(.TextMatrix(wRow, 14)) > 0 Then
            .CellBackColor = &H808080
            .CellFontBold = True
            .CellForeColor = vbWhite
        End If
        
        If checkLongNumeric(.TextMatrix(wRow, 7)) > 0 Then
            .TextMatrix(wRow, 7) = SecondsToTime(.TextMatrix(wRow, 7) / 1000)
        Else
            .TextMatrix(wRow, 7) = ""
        End If
        
        If checkLongNumeric(.TextMatrix(wRow, 8)) > 0 Then
            .TextMatrix(wRow, 8) = GetShortTime(TimeToSeconds(.TextMatrix(wRow, 0)) + .TextMatrix(wRow, 8))
        Else
            .TextMatrix(wRow, 8) = ""
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options RowLogFormat: " & Err.Number & "  " & Err.Description)
End Sub

