Attribute VB_Name = "modComDB_MetaData_Grouping_Selection"
Option Explicit

Public m_trash_booKeyCtrl(0 To 4) As Boolean
Public m_trash_booKeyShift(0 To 4) As Boolean

Public selectTrashItem(0 To 4) As Long ' selected with ctrl
Public selectTrashItemFrom(0 To 4) As Long    ' selected with shift
Public selectTrashItemTo(0 To 4) As Long



Public Sub markTheseBrowserItems_Voices(ByVal grid As MSHFlexGrid, _
                                        itemFrom As Long, itemTo As Long, _
                                        markSelectionCol As Integer)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim fromRow As Long
    Dim toRow As Long
    
    If itemFrom < itemTo Then
        fromRow = itemFrom
        toRow = itemTo
    Else
        fromRow = itemTo
        toRow = itemFrom
    End If
    
    With grid
        .Redraw = False
        For lRow = fromRow To toRow
            .TextMatrix(lRow, markSelectionCol) = "X"
        Next lRow
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "markTheseBrowserItems_Voices: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub markTheseBrowserItems_NonVoices(ByVal grid As MSHFlexGrid, _
                                        itemFrom As Long, itemTo As Long, _
                                        firstDayCol As Integer, _
                                        lastDayCol As Integer, _
                                        deleteDayCol As Integer, _
                                        searchedCol As Integer, _
                                        markSelectionCol As Integer)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim fromRow As Long
    Dim toRow As Long
    
    Dim todayDay As String
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    If itemFrom < itemTo Then
        fromRow = itemFrom
        toRow = itemTo
    Else
        fromRow = itemTo
        toRow = itemFrom
    End If
    
    With grid
        .Redraw = False
        For lRow = fromRow To toRow
            .TextMatrix(lRow, markSelectionCol) = "X"
            formatStatusColorNonVoices grid, lRow, 0, .Cols - 1, todayDay, _
                                    checkLongNumeric(.TextMatrix(lRow, firstDayCol)), checkLongNumeric(.TextMatrix(lRow, lastDayCol)), checkLongNumeric(.TextMatrix(lRow, deleteDayCol)), .TextMatrix(lRow, searchedCol), .TextMatrix(lRow, markSelectionCol)
        Next lRow
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "markTheseBrowserItems_NonVoices: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub clearSelectedBrowserItems_Voices(ByVal grid As MSHFlexGrid, _
                                        firstDayCol As Integer, _
                                        lastDayCol As Integer, _
                                        deleteDayCol As Integer, _
                                        searchedCol As Integer, _
                                        markSelectionCol As Integer)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim todayDay As String
    
    todayDay = Format(Date, "yyyy.mm.dd.")
 
    With grid
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .TextMatrix(lRow, markSelectionCol) = ""
            formatStatusColorVoices grid, lRow, 0, 3, todayDay, _
                                    checkLongNumeric(.TextMatrix(lRow, firstDayCol)), checkLongNumeric(.TextMatrix(lRow, lastDayCol)), checkLongNumeric(.TextMatrix(lRow, deleteDayCol)), .TextMatrix(lRow, searchedCol), .TextMatrix(lRow, markSelectionCol)
        Next lRow
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "clearSelectedBrowserItems_Voices: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

