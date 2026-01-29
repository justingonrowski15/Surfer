Attribute VB_Name = "modPlayflex_getplaylistWhere"
Option Explicit

Public trimOverflow As Boolean

Public Function getPlaylistWhere(row As Integer, whichHour As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer, foundRow As Integer
    Dim timeBetweenRows As Long
    Dim selGroup As Long
    Dim selGroupNext As Long
    
    Dim nextHour As Integer
    
    nextHour = whichHour + 1
    
    With frmPlayListEditor.flxPlayList
     
        If row = -1 Then
           getPlaylistWhere = -1
           'Debug.Print "case 1"
           Exit Function
        End If
        
        If checkLongNumeric(.TextMatrix(row, 28)) + checkLongNumeric(.TextMatrix(row, 21)) > 86399000 Then
            getPlaylistWhere = -1
            'Debug.Print "case 2: > 23:59:59"
            Exit Function
        End If
        
        If Mid$(.TextMatrix(row, 0), 3, 1) <> ":" Then
            getPlaylistWhere = -1
            Exit Function
        End If
    
        If checkNumeric(Left$(.TextMatrix(row, 0), 2)) > whichHour Then
            'Debug.Print "case 3: " & checkNumeric(left$(.TextMatrix(row, 0), 2)) & " > " & whichHour
            If trimOverflow = True Then
                getPlaylistWhere = -1
            Else
                getPlaylistWhere = findNextHourRow(whichHour)
            End If
            'AdminWriteEditor "case 3: " & checkNumeric(Left$(.TextMatrix(row, 0), 2)) & " > " & whichHour & " FOUND: " & getPlaylistWhere
            Exit Function
        End If
    
        ' issue by playlists with none fixed rows: row value is somethimes last row... this will cause err.
        If row = .Rows - 1 Then
            row = row - 1
            'Debug.Print "case 4: row = .Rows - 1 " & row & " " & .Rows - 1
        End If
        
        For lRow = row To .Rows - 1
            
            timeBetweenRows = checkLongNumeric(.TextMatrix(lRow + 1, 28)) - (checkLongNumeric(.TextMatrix(lRow, 28)) + checkLongNumeric(.TextMatrix(lRow, 21)))
            
            If checkNumeric(.TextMatrix(lRow, 77)) = nextHour Then
                foundRow = lRow
                Exit For
            ElseIf timeBetweenRows > 0 Then
                foundRow = lRow + 1
                Exit For
            End If
            
'            If timeBetweenRows > 0 Then
'                foundRow = lRow
'                Exit For
'            Else
'               'Debug.Print "timeBetweenRows: " & timeBetweenRows
'            End If
            
        Next lRow
        
        getPlaylistWhere = foundRow ' + 1
    End With

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor getPlaylistWhere: " & Err.Number & "  line: " & Erl & " " & Err.Description & "row: " & row & " foundrow: " & foundRow & " (+1) lastrow: " & frmPlayListEditor.flxPlayList.Rows - 1)
End Function

Public Function getPlaylistWhere_Mode2(selItem As String, row As Integer, whichHour As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim foundRow As Integer
    Dim timeBetweenRows As Long
    Dim nextHour As Integer
    
    nextHour = whichHour + 1
    
    With frmPlayListEditor.flxPlayList
     
        If row = -1 Then
           getPlaylistWhere_Mode2 = -1
           'Debug.Print "case 1: row=-1"
           Exit Function
        End If
        
        If checkLongNumeric(.TextMatrix(row, 28)) + checkLongNumeric(.TextMatrix(row, 21)) > 86399000 Then
            getPlaylistWhere_Mode2 = -2
            'Debug.Print "case 2: > 23:59:59"
            Exit Function
        End If
        
        If Mid$(.TextMatrix(row, 0), 3, 1) <> ":" Then
            'Debug.Print "case: " & Mid$(.TextMatrix(row, 0), 3, 1) & " <> :"
            getPlaylistWhere_Mode2 = -3
            Exit Function
        End If
        
        ' this is the difference between mode1 and mode 2
        If checkNumeric(Left$(.TextMatrix(row, 0), 2)) > whichHour Then
           ' AdminWriteEditor "case 3: " & selItem & " " & checkNumeric(Left$(.TextMatrix(row, 0), 2)) & " > " & whichHour
            'Debug.Print "case 3: " & checkNumeric(Left$(.TextMatrix(row, 0), 2)) & " > " & whichHour
            getPlaylistWhere_Mode2 = findNextHourRow(whichHour)
            Exit Function
        End If
    
        ' issue by playlists with none fixed rows: row value is sometimes last row... this will cause err.
        If row = .Rows - 1 Then
            row = row - 1
            'Debug.Print "case 4: row = .Rows - 1 " & row & " " & .Rows - 1
        End If
        
        For lRow = row To .Rows - 1
            
            timeBetweenRows = checkLongNumeric(.TextMatrix(lRow + 1, 28)) - (checkLongNumeric(.TextMatrix(lRow, 28)) + checkLongNumeric(.TextMatrix(lRow, 21)))
            
            If checkNumeric(.TextMatrix(lRow, 77)) = nextHour Then
                foundRow = lRow
                Exit For
            ElseIf timeBetweenRows > 0 Then
                foundRow = lRow + 1
                Exit For
            End If
            
        Next lRow
        
        getPlaylistWhere_Mode2 = foundRow
        
    End With

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor getPlaylistWhere_Mode2: " & Err.Number & "  line: " & Erl & " " & Err.Description & "row: " & row & " foundrow: " & foundRow & " (+1) lastrow: " & frmPlayListEditor.flxPlayList.Rows - 1)
End Function

Public Function findFirstSongPosition_AfterOtherElements(thisHour As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim toRow As Integer
    Dim selHour As Integer
    Dim findRow As Integer
    Dim timeBetweenRows As Long
    
    With frmPlayListEditor.flxPlayList
        toRow = .Rows - 1
        For lRow = 1 To toRow
            selHour = checkNumeric(.TextMatrix(lRow, 77))
            
            If selHour = thisHour Then
                'Debug.Print .TextMatrix(lRow, 0) & " " & .TextMatrix(lRow, 2)
                findRow = lRow + 1
                Exit For
            End If
        Next lRow
       
        For lRow = findRow To toRow
            If .TextMatrix(lRow, 14) <> "SYSTEM" Then
                timeBetweenRows = checkLongNumeric(.TextMatrix(lRow + 1, 28)) - (checkLongNumeric(.TextMatrix(lRow, 28)) + checkLongNumeric(.TextMatrix(lRow, 21)) + checkLongNumeric(.TextMatrix(lRow, 37)))
                If timeBetweenRows > 0 Then
                    findRow = lRow + 1
                    Exit For
                End If
                If selHour > thisHour Then Exit For
            Else
                findRow = lRow
                Exit For
            End If
        Next lRow
        
'        For lRow = findRow To toRow
'            selHour = checkNumeric(.TextMatrix(lRow, 77))
'            timeBetweenRows = checkLongNumeric(.TextMatrix(lRow + 1, 28)) - (checkLongNumeric(.TextMatrix(lRow, 28)) + checkLongNumeric(.TextMatrix(lRow, 21)))
'            'Debug.Print "timeBetweenRows: " & timeBetweenRows
'            If timeBetweenRows > 0 Then
'                findRow = lRow + 1
'                Exit For
'            End If
'            If selHour > thisHour Then Exit For
'        Next lRow
    End With
    
    findFirstSongPosition_AfterOtherElements = findRow
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor findFirstSongPosition_AfterOtherElements: " & Err.Number & "  " & Err.Description)
End Function

Public Function findFirstPosition_AfterClockStart(thisHour As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim toRow As Integer
    Dim selHour As Integer
    Dim findRow As Integer
    Dim timeBetweenRows As Long
    
    With frmPlayListEditor.flxPlayList
        toRow = .Rows - 1
        For lRow = 1 To toRow
            If .TextMatrix(lRow, 14) = "SYSTEM" Then
                selHour = checkNumeric(.TextMatrix(lRow, 77))
                If selHour = thisHour Then
                    'Debug.Print .TextMatrix(lRow, 0) & " " & .TextMatrix(lRow, 2)
                    findRow = lRow + 1
                    Exit For
                End If
            End If
        Next lRow
    End With
    
    findFirstPosition_AfterClockStart = findRow
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor findFirstPosition_AfterClockStart: " & Err.Number & "  " & Err.Description)
End Function


Public Function getSongPositionInTemplate(selHour As Integer, selItem As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim foundRow As Integer
    
    'initial value, disable change song if not found
    foundRow = -1
    
    With frmPlayListEditor.flxPlayList
        For lRow = 2 To .Rows - 2
            If checkNumeric(.TextMatrix(lRow, 77)) = selHour Then
                If checkNumeric(.TextMatrix(lRow, 7)) = selItem Then
                    If .TextMatrix(lRow, 1) = "d" Then
                        foundRow = lRow
                        Exit For
                    End If
                End If
            End If
        Next lRow
    End With
    
    getSongPositionInTemplate = foundRow
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor getSongPositionInTemplate: " & Err.Number & "  " & Err.Description)
End Function

Public Function getJinglePositionInTemplate(selHour As Integer, selItem As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim foundRow As Integer
    
    'initial value, disable change song if not found
    foundRow = -1
    
    With frmPlayListEditor.flxPlayList
        For lRow = 2 To .Rows - 2
            If checkNumeric(.TextMatrix(lRow, 77)) = selHour Then
                If checkNumeric(.TextMatrix(lRow, 7)) = selItem Then
                    If .TextMatrix(lRow, 1) = "s" Then
                        foundRow = lRow
                        Exit For
                    End If
                End If
            End If
        Next lRow
    End With
    
    getJinglePositionInTemplate = foundRow
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor getjinglePositionInTemplate: " & Err.Number & "  " & Err.Description)
End Function

Public Function getPositionInTemplate(selFlag As String, selHour As Integer, selItem As Integer) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim foundRow As Integer
    
    If selFlag = "O" Then
        selFlag = "d"
    ElseIf selFlag = "J" Then
        selFlag = "s"
    End If
    
    'initial value, disable change song if not found
    foundRow = -1
    
    With frmPlayListEditor.flxPlayList
        For lRow = 2 To .Rows - 2
            If .TextMatrix(lRow, 1) = "d" Or .TextMatrix(lRow, 1) = "s" Then
                If checkNumeric(.TextMatrix(lRow, 77)) = selHour Then
                    If checkNumeric(.TextMatrix(lRow, 7)) = selItem Then
                        If .TextMatrix(lRow, 1) = selFlag Then
                            foundRow = lRow
                            Exit For
                        End If
                    End If
                End If
            End If
        Next lRow
    End With
    
    If foundRow < 2 Then Debug.Print selFlag & " " & selHour & " " & selItem & " found: " & foundRow
    
    getPositionInTemplate = foundRow
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Editor getPositionInTemplate: " & Err.Number & "  " & Err.Description)
End Function
