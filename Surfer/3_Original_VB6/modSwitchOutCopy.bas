Attribute VB_Name = "modSwitchOutCopy"
Option Explicit

Private Type adItem
    adBlockType As Long              ' added 090602 in the place of ID ' adType changed to adBlockType
    playTime As String * 8
    adID As Long
    adSoundTitle As String * 100
    adSoundLength As Long
    adSoundID As Long
    adBlockID As Long
    adClx As Long
    adFlag As String * 1
    adCategory As Long
    adStrict As Long
    adHigh As Long
    adFree1 As String * 5
    adClxUniqID As Long
End Type


Public radioArray() As String
Public radioTitleArray() As String

' radio
Public Const defTblRadios As String = "strRadios"
Public Const defRadioPrmID As String = "ID"
Public Const defRadioID As String = "radioID"
Public Const defRadioTitle As String = "title"
Public Const defRadioShTitle As String = "shTitle"

Public editGridRow As Integer
Public editGridCol As Integer
Public disableCBOChangeEvent As Boolean


Public Sub setRadioArray()
On Error GoTo ErrorHandler
    
    Erase radioArray
    radioArray = getAngleArray_Structures("rádiók t.", defTblRadios, defRadioID, defRadioShTitle)
    
    Erase radioTitleArray
    radioTitleArray = getAngleArray_Structures("rádiók t.", defTblRadios, defRadioID, defRadioTitle)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setRadioArray: " & Err.Number)
End Sub


Public Sub initRadioPathsFlex()
On Error GoTo ErrorHandler

    With frm42SwitchOutCopy.flxRadioPaths
        .Clear
        .Rows = 2
        .Cols = 6
        .FixedRows = 1
        .FixedCols = 0
        
        .Row = 0
        .ColWidth(0) = 0        ' Radio ID
        .ColWidth(1) = 2600     ' Radio
        .ColWidth(2) = 0        ' is remote or not ID
        .ColWidth(3) = 1000     ' is remote or Yes/No
        .ColWidth(4) = (.Width * Screen.TwipsPerPixelX) - (.ColWidth(1) + .ColWidth(3) + 260)      'path
        .ColWidth(5) = 0
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = sysCaptions_common_metadata(69)
        .TextMatrix(0, 2) = ""
        .TextMatrix(0, 3) = sysCaptions_switchoutcopy_expression(1)
        .TextMatrix(0, 4) = sysCaptions_switchoutcopy_expression(2)
        .TextMatrix(0, 5) = ""
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initRadioPathsFlex: " & Err.Description & " " & Erl)
End Sub

Public Sub fillRadioPathsGrid()
On Error GoTo ErrorHandler
    
    Dim R As Long
    Dim where As Integer
    Dim thisRadio As String
    
    With frm42SwitchOutCopy.flxRadioPaths
        For R = LBound(radioArray) To UBound(radioArray)
            thisRadio = getAvailableElementString(radioTitleArray, R)
            If Len(thisRadio) > 0 Then
                where = .Rows
                .AddItem "", where
                .TextMatrix(where, 0) = R
                .TextMatrix(where, 1) = thisRadio
                .TextMatrix(where, 2) = defRemoteSwitchOutEnabled(R)
                .TextMatrix(where, 3) = getYesNoValue(defRemoteSwitchOutEnabled(R))
                .TextMatrix(where, 4) = defRemoteSwitchOutServerPath(R)
            End If
        Next R
        
        If Len(Trim$(.TextMatrix(1, 1))) = 0 Then .RemoveItem 1
    End With
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fillRadioPathsGrid: " & Err.Description & " " & Erl)
End Sub

Public Sub GridEditText(callerIndexIs As Integer, grid As MSHFlexGrid, txtBox As TextBox, selRow As Long, selCol As Integer)
10    On Error GoTo ErrorHandler

         editGridRow = selRow
         editGridCol = selCol

20       With grid
30            If selRow = 0 Then Exit Sub
40            .Col = selCol
              'use correct font
50            txtBox.FontName = .FontName
60            txtBox.FontSize = .FontSize

              'position the edit box
70            txtBox.Left = (.CellLeft / Screen.TwipsPerPixelX) + .Left
80            txtBox.top = (.CellTop / Screen.TwipsPerPixelY) + .top
90            txtBox.Height = (.CellHeight / Screen.TwipsPerPixelY)
100           txtBox.Width = (.CellWidth / Screen.TwipsPerPixelX)
110           txtBox.Visible = True
120           txtBox.Locked = False
140           txtBox.ZOrder 0
130           txtBox.SetFocus
              
              'preservedGridEditTop = txtBox.top
150       End With

160   Exit Sub
ErrorHandler:
170       Call ErrorLogWrite("ERR", "GridEditText" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Sub GridEditCBO(callerIndexIs As Integer, grid As MSHFlexGrid, cbo As DataCombo, selRow As Long, selCol As Integer)
10    On Error GoTo ErrorHandler

         editGridRow = selRow
         editGridCol = selCol
         
20       With grid

30            If selRow = 0 Then Exit Sub
40            .Col = selCol
              'use correct font
50            cbo.Font.name = .FontName
60            cbo.Font.Size = .FontSize

              'position the edit box
70            cbo.Left = (.CellLeft / Screen.TwipsPerPixelX) + .Left
80            cbo.top = (.CellTop / Screen.TwipsPerPixelY) + .top
90            cbo.Width = .CellWidth / Screen.TwipsPerPixelX
100           cbo.Visible = True
110           cbo.ZOrder 0
              
              ' release boolean value, enable change event after it is visible
120           disableCBOChangeEvent = False
           
130           cbo.SetFocus
140       End With

150   Exit Sub
ErrorHandler:
160       Call ErrorLogWrite("ERR", "GridEditCBO" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Function getAngleArray_Structures(callerIS As String, angleTable As String, IDfield As String, titleField As String)
On Error GoTo ErrorHandler
    
    Dim angleArray() As String
    
    Dim i As Long
    
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLStructures 'old: checkDatabase_Structures dbStructureDatabase
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & angleTable & " order by " & IDfield, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        i = rs(IDfield)
        If i > 0 Then
            ReDim Preserve angleArray(i)
            angleArray(i) = "" & rs(titleField)
            'Debug.Print Format(rs(titleField))
        End If
        rs.MoveNext
    Loop
    
    'Debug.Print " "
    
    rs.close
    Set rs = Nothing
    
    getAngleArray_Structures = angleArray
    
    CloseConnection "structure", False

ExitFromFunction:
    Exit Function
ErrorHandler:
    If Err.Number = -2147467259 Then
        openSQLconnectionSelected "structure", frm42NETDatabase.conSQLStructures, False
    ElseIf Err.Number = -2147418113 Then
        Call ErrorLogWrite("ERR", "getAngleArray_Structures: " & callerIS & " " & Err.Number & " " & Err.Description & " " & Erl)
        Resume ExitFromFunction
    Else
        Call ErrorLogWrite("ERR", "getAngleArray_Structures: " & callerIS & " " & Err.Number & " " & Err.Description & Erl)
        Set rs = Nothing
        getAngleArray_Structures = angleArray
    End If
End Function

Public Sub processCopyAdDispoAndFiles(selRadioID As Long)
On Error GoTo ErrorHandler
    
    Dim D As Integer
    Dim todayDate As Date
    Dim thisDate As Date
    
    Dim thisRadio As String
    Dim thisRadioMaster As String
    
    Dim thisTargetPath_NormalDispo As String
    Dim thisTargetPath_XMLDispo As String
    Dim thisTargetPath_Files As String
    
    Dim thisDispoFile As String
    Dim thisTargetDispoFileName_Normal As String
    Dim thisTargetDispoFile As String
    
    todayDate = FormatDateTime$(Date, vbShortDate)
    thisRadio = getAvailableElementString(radioArray, selRadioID)
    
    thisRadioMaster = "novisad"
    
    thisTargetPath_NormalDispo = defRemoteSwitchOutServerPath(selRadioID)
    If Right$(thisTargetPath_NormalDispo, 1) <> "\" Then thisTargetPath_NormalDispo = thisTargetPath_NormalDispo & "\"
    thisTargetPath_NormalDispo = thisTargetPath_NormalDispo & "42NET\commertials\" & thisRadio & "\"
    MakeSureDirectoryPathExists thisTargetPath_NormalDispo
    
    thisTargetPath_XMLDispo = defRemoteSwitchOutServerPath(selRadioID)
    If Right$(thisTargetPath_XMLDispo, 1) <> "\" Then thisTargetPath_XMLDispo = thisTargetPath_XMLDispo & "\"
    thisTargetPath_XMLDispo = thisTargetPath_XMLDispo & "42NET\commertials\" & thisRadio & "_ORM_WEB\"
    MakeSureDirectoryPathExists thisTargetPath_XMLDispo
    
    thisTargetPath_Files = defRemoteSwitchOutServerPath(selRadioID)
    If Right$(thisTargetPath_Files, 1) <> "\" Then thisTargetPath_Files = thisTargetPath_Files & "\"
    thisTargetPath_Files = thisTargetPath_Files & "DATA-COMMERCIALS\"
    MakeSureDirectoryPathExists thisTargetPath_Files
    
    writeLog "COPY " & getAvailableElementString(radioArray, selRadioID)
    
    frm42SwitchOutCopy.fraMainProgressbar.Visible = True
    
    For D = 0 To 9
        thisDate = todayDate + D
        thisDispoFile = defCommonPath & "commertials\" & thisRadio & "\" & thisRadio & Format$(thisDate, "yyMMdd") & ".ad"
        If sFileExist(thisDispoFile) = True Then
            writeLog "COPY dispo for " & thisDate
            dispoFlexInit
            AdRead thisDispoFile
            thisTargetDispoFileName_Normal = thisRadio & Format$(thisDate, "yyMMdd") & ".ad"
            thisTargetDispoFile = thisTargetPath_NormalDispo & thisTargetDispoFileName_Normal
            
            ' make sure they are not equal
            If LCase(thisDispoFile) <> LCase(thisTargetDispoFile) Then
                Call CopyFast(thisDispoFile, thisTargetDispoFile, frm42SwitchOutCopy.pgbMainProgressBar)
            End If
           
            processCopyNewFiles thisTargetPath_Files
            
            thisDispoFile = defCommonPath & "commertials\" & thisRadioMaster & "\" & thisRadioMaster & Format$(thisDate, "yyMMdd") & ".ad"
            dispoFlexInit
            AdRead thisDispoFile
            createCompatingLengthCommand
            
            thisTargetDispoFileName_Normal = thisRadio & Format$(thisDate, "yyMMdd") & ".len"

            Call CopyFast("C:\tmp.len", thisTargetPath_NormalDispo & thisTargetDispoFileName_Normal, frm42SwitchOutCopy.pgbMainProgressBar)
        End If
        'Debug.Print "" & thisDate & " " & thisDispoFile
    Next D
    
    frm42SwitchOutCopy.fraMainProgressbar.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "processCopyAdDispoAndFiles: " & Err.Description & " " & Erl)
End Sub

Public Sub dispoFlexInit()
    With frm42SwitchOutCopy.flxAdsDispo
        .ScrollBars = flexScrollBarBoth
        .Clear
        .Rows = 1
        .Cols = 18
        
        ' Column headings.
        .Row = 0: .Col = 0: .CellAlignment = vbCenter
        
        .FixedRows = 0
        .FixedCols = 0
        .ColWidth(0) = 600 'playTime
        .ColWidth(1) = 280 'empty
        
        .Row = 0: .Col = 2: .CellAlignment = flexAlignLeftCenter
        .ColWidth(2) = 4350 'title
        .ColWidth(3) = 300 'picture
      
        .ColWidth(4) = 460 'procent
        .ColWidth(5) = 0 'soundID
        .ColWidth(6) = 0 'blockID
        .ColWidth(7) = 0 'clxID
        .ColWidth(8) = 0 'flag
        .ColWidth(9) = 600 '** short length
        .ColWidth(10) = 0
        .ColWidth(11) = 0 'msLength
        .ColWidth(12) = 0 'adID
        .ColWidth(13) = 0 'adCategory
        .ColWidth(14) = 0 'adStrict
        .ColWidth(15) = 0 'adHigh
        .ColWidth(16) = 0 'uniqID
        .ColWidth(17) = 0 'adType added 090602
        
        .Col = 4
        .Row = 0
        .CellFontBold = False
        
        .Rows = .Rows - 1
    End With
    
End Sub


Public Sub AdRead(ByVal selFileName As String)
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long
    Dim where As Long
    Dim i As Long
    Dim j As Long
    Dim reklam As adItem
    
    Dim R As Integer
    
    Dim selSoundID As Long
    Dim selSoundFile As String
    Dim selSoundMSlength As Long
    
    file_name = selFileName
        
    With frm42SwitchOutCopy.flxAdsDispo
        .Clear
        .Redraw = False
        
        .Rows = 1
        where = 1
        i = 1
        j = 1
        
        fnum = FreeFile
        Open file_name For Random As fnum Len = Len(reklam)
        
        Do While Not EOF(fnum)
            DoEvents
            Get fnum, i, reklam
           
            .AddItem "", where
            .TextMatrix(where, 0) = Trim(reklam.playTime)
            .TextMatrix(where, 1) = ""
            .Row = where
            .Col = 2
            .CellAlignment = flexAlignLeftCenter
            .TextMatrix(where, 2) = Trim(reklam.adSoundTitle)
            .TextMatrix(where, 4) = ""
            
            .TextMatrix(where, 11) = reklam.adSoundLength
            
            If reklam.adFlag = "i" Then
               .TextMatrix(where, 5) = reklam.adSoundID
            Else
                .TextMatrix(where, 5) = 0
                .TextMatrix(where, 3) = ""
            End If
           
            .TextMatrix(where, 6) = reklam.adBlockID
            .TextMatrix(where, 7) = reklam.adClx
            .TextMatrix(where, 8) = reklam.adFlag
            .TextMatrix(where, 9) = GetShortTime(checkLongNumeric(.TextMatrix(where, 11)) / 1000)
            
            .TextMatrix(where, 12) = reklam.adID
            .TextMatrix(where, 13) = reklam.adCategory
            .TextMatrix(where, 14) = reklam.adStrict
            .TextMatrix(where, 15) = reklam.adHigh
            .TextMatrix(where, 16) = reklam.adClxUniqID
            .TextMatrix(where, 17) = reklam.adBlockType
             
            where = where + 1
            i = i + 1
        Loop
        
        Close fnum
        .RemoveItem 0
        .Rows = .Rows - 1
        .Redraw = True
    End With

Exit Sub
ErrorHandler:
    Close fnum
    frm42SwitchOutCopy.flxAdsDispo.Redraw = True
    Call ErrorLogWrite("ERR", "AdRead: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub createCompatingLengthCommand()
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim blockLength As Long
    
    Dim blockArray_BlockTime() As Long
    Dim blockArray_BlockLength() As Long
    Dim newIndex As Integer
    Dim i As Integer
    
    Dim lengthCommand As String
    
    With frm42SwitchOutCopy.flxAdsDispo
        For lRow = .Rows - 1 To 0 Step -1
            If .TextMatrix(lRow, 8) = "i" Then
                blockLength = blockLength + checkLongNumeric(.TextMatrix(lRow, 11))
            ElseIf .TextMatrix(lRow, 8) = "b" Then
                
                ReDim Preserve blockArray_BlockTime(newIndex)
                ReDim Preserve blockArray_BlockLength(newIndex)
                
                blockArray_BlockTime(newIndex) = TimeToMS(.TextMatrix(lRow, 0) & ":00")
                blockArray_BlockLength(newIndex) = blockLength
                
                ' reset
                blockLength = 0
                
                newIndex = newIndex + 1
            End If
            
        Next lRow
    End With
    
    For i = 0 To UBound(blockArray_BlockTime)
        lengthCommand = lengthCommand & blockArray_BlockTime(i) & "~" & blockArray_BlockLength(i) & "!"
    Next i
    
    WriteStringToFile_Security "C:\tmp.len", lengthCommand
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "createCompatingLengthCommand: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub SaveAd(ByVal selFileTitle As String, ByVal selFileName As String, ByVal selTargetPath As String)
On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long, where As Long
    Dim reklam As adItem
    Dim lRow As Integer
    
    Dim thisSoundID As Long
    Dim thisSoundFile As String
    Dim newFileExtension As String
    Dim newFileName As String
    Dim targetFile As String
    
    Dim soundFound As Boolean
    
    fnum = FreeFile
    file_name = selFileName
    
    If sFileExist(file_name) = True Then
        Kill file_name
    End If
    
    Open file_name For Random As fnum Len = Len(reklam)
    
    With frm42SwitchOutCopy.flxAdsDispo
        For lRow = 0 To .Rows - 1
            where = where + 1
            
            reklam.playTime = .TextMatrix(lRow, 0)
            reklam.adFlag = .TextMatrix(lRow, 8)
            
            If .TextMatrix(lRow, 8) = "i" Then
                ' reset
                soundFound = False
                
                thisSoundID = checkLongNumeric(.TextMatrix(lRow, 5))
                If thisSoundID > 0 Then
                    thisSoundFile = GetTotalPath("R", thisSoundID)
                    If sFileExist(thisSoundFile) = True Then
                        newFileExtension = GetSoundExtension(thisSoundFile)
                        newFileName = "R" & Format(thisSoundID, "0000000") & "_" & Left$(.TextMatrix(lRow, 2), 30) & "." & newFileExtension
                        
                        soundFound = True
                        reklam.adSoundID = thisSoundID
                        reklam.adSoundTitle = newFileName
                        .TextMatrix(lRow, 2) = newFileName
                    End If
                End If
                
                If soundFound = False Then
                    reklam.adSoundTitle = .TextMatrix(lRow, 2)
                    .TextMatrix(lRow, 5) = 0
                End If
            Else
                reklam.adSoundID = checkLongNumeric(.TextMatrix(lRow, 5))
                reklam.adSoundTitle = .TextMatrix(lRow, 2)
            End If
            
            
            reklam.adBlockID = .TextMatrix(lRow, 6)
            reklam.adClx = .TextMatrix(lRow, 7)
            
            reklam.adSoundLength = .TextMatrix(lRow, 11)        ' added 090618, used as length for items and maxlength for blocks
            reklam.adID = .TextMatrix(lRow, 12)
            reklam.adCategory = .TextMatrix(lRow, 13)
            reklam.adStrict = .TextMatrix(lRow, 14)
            reklam.adHigh = .TextMatrix(lRow, 15)
            reklam.adFree1 = ""
            reklam.adClxUniqID = .TextMatrix(lRow, 16)
            reklam.adBlockType = .TextMatrix(lRow, 17)
            
            Put fnum, where, reklam
        Next lRow
        
        Close fnum
        
        For lRow = 0 To .Rows - 1
            If .TextMatrix(lRow, 8) = "i" Then
                thisSoundID = checkLongNumeric(.TextMatrix(lRow, 5))
                
                If thisSoundID > 0 Then
                    thisSoundFile = GetTotalPath("R", thisSoundID)
                    newFileName = .TextMatrix(lRow, 2)
                    targetFile = selTargetPath & newFileName
                    If sFileExist(targetFile) = False Then
                        Call CopyFast(thisSoundFile, targetFile, frm42SwitchOutCopy.pgbMainProgressBar)
                        frm42SwitchOutCopy.asxMainProgressbar.Caption = selFileTitle & " " & newFileName
                    End If
                End If
            End If
        Next lRow
    End With
    
    
Exit Sub
ErrorHandler:
    Close fnum
    frm42SwitchOutCopy.flxAdsDispo.Redraw = True
    Call ErrorLogWrite("ERR", "SaveAd: " & Err.Number & "  " & Err.Description)
End Sub

'Private Sub processCreateXMLFromDispo(selRadioID As Long, selXMLDispoPath As String, selDispoDay As Date)
'On Error GoTo ErrorHandler
'
'    Dim lRow As Integer
'   ' Dim
'
'    With frm42SwitchOutCopy.flxAdsDispo
'        .Redraw = False
'        For lRow = 0 To .Rows - 1
'
'        Next lRow
'        .Redraw = True
'    End With
'
'Exit Sub
'ErrorHandler:
'    frm42SwitchOutCopy.flxAdsDispo.Redraw = True
'    Call ErrorLogWrite("ERR", "processCreateXMLFromDispo: " & Err.Number & "  " & Err.Description)
'End Sub

Private Sub processCopyNewFiles(selTargetPath As String)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer

    Dim thisID As Long
    Dim thisFile As String
    Dim targetExtension As String
    Dim targetDir As String
    Dim targetFile As String

    With frm42SwitchOutCopy.flxAdsDispo
        .Redraw = False
        For lRow = 0 To .Rows - 1
            If .TextMatrix(lRow, 8) = "i" Then
                thisID = checkLongNumeric(.TextMatrix(lRow, 5))
                If thisID > 0 Then
                    targetDir = selTargetPath & get42SoundDir("R", thisID)
                    If Right$(targetDir, 1) <> "\" Then targetDir = targetDir & "\"
                    MakeSureDirectoryPathExists targetDir
                    
                    thisFile = GetTotalPath("R", thisID)

                    If sFileExist(thisFile) = True Then
                        targetFile = targetDir & "R" & Format(thisID, "0000000") & ".rad" ' & targetExtension
                        If sFileExist(targetFile) = False Then
                            Call CopyFast(thisFile, targetFile, frm42SwitchOutCopy.pgbMainProgressBar)
                            frm42SwitchOutCopy.asxMainProgressbar.Caption = "R" & Format(thisID, "0000000")
                        End If
                    End If
                End If
            End If
        Next lRow
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    frm42SwitchOutCopy.flxAdsDispo.Redraw = True
    Call ErrorLogWrite("ERR", "processCopyNewFiles: " & Err.Number & "  " & Err.Description)
End Sub
