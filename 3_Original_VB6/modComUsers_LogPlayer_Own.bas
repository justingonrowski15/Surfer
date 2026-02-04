Attribute VB_Name = "modComUsers_LogPlayer_Own"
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

Public Sub LogWrite(targetRadio As String, channel As Integer, playTime As String, flag As String, action As String, PlayItem As String, L1 As Long, nextStart As Long, ID As Long, perfID As Long, PlayTimeMSC As Long, PlayTimeMSCEnd As Long, exactTimeMS As Long, logStringValues As String)
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long
    Dim fHossz As Long
    Dim logSor As logItem
    
    Dim appLogPath As String
    
    If defIsInLocalPathMode = True Then Exit Sub
        
    DoEvents
    
    If defIsEditor = 0 Then
        appLogPath = defLogPath & targetRadio & "\"
    Else
        appLogPath = getAppLogPath_Player(targetRadio, Date, "player_editor")
    End If
    
    If flag = "X" Then addNewPlayerLogEventGlobal "error-X", "track: " & channel & " kód: " & action, PlayItem
    
    If DirExists(appLogPath) = False Then
        If MakeSureDirectoryPathExists(appLogPath) = 0 Then
            Call ErrorLogWrite("ERR", "Can't find log path: " & appLogPath)
            Exit Sub
        End If
    End If
    
    file_name = appLogPath & targetRadio & Format(Date, "yyMMdd") & ".log"
    
    fnum = FreeFile
    Open file_name For Random As #fnum Len = Len(logSor)
  
'    ' this part replaced 90626 with fHossz = LOF(fnum) \ Len(logSor)
'    Do While Not EOF(fnum)
'        DoEvents
'        where = where + 1
'        Get #fnum, where, logSor
'    Loop
   
    logSor.exactTime = Format(Now, "HH:mm:ss")
    logSor.channel = channel
    logSor.playTime = playTime
    logSor.flag = flag
    logSor.action = action
    logSor.PlayItem = PlayItem
    logSor.L1 = L1 / 1000
    logSor.NextStartTime = nextStart / 1000
    logSor.PlayTimeMSC = PlayTimeMSC
    logSor.PlayTimeMSCEnd = PlayTimeMSCEnd

    logSor.logString = logStringValues
    logSor.Difference = getTheTimeInMS

    logSor.archAutomation = ""
    
    fHossz = LOF(fnum) \ Len(logSor)   '

    Put #fnum, fHossz + 1, logSor

    Close #fnum

ExitFromSub:
    Exit Sub
ErrorHandler:
    Close #fnum
    WriteLog "LOG error: " & Err.Description & " " & file_name
    Resume ExitFromSub
End Sub

