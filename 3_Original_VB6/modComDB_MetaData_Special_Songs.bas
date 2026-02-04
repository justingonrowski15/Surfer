Attribute VB_Name = "modComDB_MetaData_Special_Songs"
Option Explicit

Public filterColorEmpty As Long
Public filterColorFilled As Long

Public filterButtonClicked As Integer


Public Sub setFilterFillColors()
On Error GoTo ErrorHandler
    
    filterColorEmpty = &HFF00&
    filterColorFilled = &HFF&
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setFilterFillColors: " & Err.Number)
End Sub

Public Sub initDayFilterGrid(callerIS As String)
On Error GoTo ErrorHandler

    Dim lRow As Integer
    Dim lCol As Integer
    Dim wDayName As String
     
    With frm42MetaData
        With .flxDayFilter
            .Redraw = False
            .Width = 3400
            .Height = 5300
            
            .Clear
            .Cols = 8
            .Rows = 25
            .ColWidth(0) = 440
            .RowHeight(0) = 220
            
            
            For lRow = 1 To 24
                .TextMatrix(lRow, 0) = Format(lRow - 1, "00") & " "
                .RowHeight(lRow) = 210
                
                For lCol = 1 To 7
                    .Row = lRow
                    .Col = lCol
                    .CellBackColor = &HFF00&
                Next lCol
            Next lRow
            
            For lCol = 1 To 7
                .ColWidth(lCol) = 420
                wDayName = GetShortDayNameNormal(lCol)
                If Len(wDayName) = 1 Then wDayName = " " & wDayName
                .TextMatrix(0, lCol) = wDayName
            Next lCol
            .Redraw = True
        End With
    End With

Exit Sub
ErrorHandler:
    frm42MetaData.flxDayFilter.Redraw = True
    Call ErrorLogWrite("ERR", "initDayFilterGrid: " & Err.Number)
End Sub

Public Sub showSoundFilterCommand(filterCommand As String)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim lCol As Integer
    
    Dim thisFilterCommand As String
    Dim fIndex As Integer
    Dim fValue As String
    
    Dim tempstring As String
    
    thisFilterCommand = Trim$(filterCommand)
    
    With frm42MetaData.flxDayFilter
        .Redraw = False
        For lRow = 1 To 24
            For lCol = 1 To 7
                .Row = lRow
                .Col = lCol
                
                fIndex = fIndex + 1
                fValue = Mid$(thisFilterCommand, fIndex, 1)
                tempstring = tempstring & fValue
                
                Select Case fValue
                    Case "0"
                        .CellBackColor = filterColorEmpty
                    Case "1"
                        .CellBackColor = filterColorFilled
                End Select
            Next lCol
        Next lRow
        
        For lRow = 1 To 24
            For lCol = 1 To 7
                .Row = lRow
                .Col = lCol
                
                fIndex = fIndex + 1
                fValue = Mid$(thisFilterCommand, fIndex, 1)
                tempstring = tempstring & fValue
                
                Select Case fValue
                    Case "0"
                        .CellBackColor = filterColorEmpty
                    Case "1"
                        .CellBackColor = filterColorFilled
                End Select
            Next lCol
        Next lRow
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "showSoundFilterCommand: " & Err.Description & " " & Erl)
End Sub

Public Function createSoundFilterCommand() As String
On Error GoTo ErrorHandler
    
    Dim filterCommand As String
    Dim lRow As Integer
    Dim lCol As Integer
    Dim anyFiltered As Boolean
    
    With frm42MetaData.flxDayFilter
        .Redraw = False
        For lRow = 1 To 24
            For lCol = 1 To 7
                .Row = lRow
                .Col = lCol
                
                If .CellBackColor = filterColorEmpty Then
                    filterCommand = filterCommand & "0"
                Else
                    filterCommand = filterCommand & "1"
                    If anyFiltered = False Then anyFiltered = True
                End If
            Next lCol
        Next lRow
        .Redraw = True
    End With
    
    filterCommand = Trim$(filterCommand)
    ' write in database only if anything filtered
    If anyFiltered = True Then
        createSoundFilterCommand = filterCommand
    Else
        createSoundFilterCommand = " "
    End If
    
'    If callerIS = "song" Then
'        Call executeQuery_Main("UPDATE " & defTblSong & " SET " & defSongFilterCommand & " = '" & filterCommand & "' WHERE " & defSongID & " = " & selID)
'    ElseIf callerIS = "signal" Then
'        Call executeQuery_Main("UPDATE " & defTblSignal & " SET " & defSignalFilterCommand & " = '" & filterCommand & "' WHERE " & defSignalID & " = " & selID)
'    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createSoundFilterCommand: " & Err.Number)
End Function

Public Function getNextSongID() As Long
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    ' check frm42netdatabase.conSQLsongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.Open "SELECT max(" & def_00_DataID & ") FROM " & defTblSong, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    getNextSongID = rs(0) + 1
    
    rs.close
    Set rs = Nothing
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getNextSongID: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
    CloseConnection "songs", False
End Function
