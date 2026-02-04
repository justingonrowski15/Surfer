Attribute VB_Name = "modOwn_Functions"
Option Explicit

'-------------------------
'some useful functions :)
'-------------------------
Public Declare Function GetTickCount Lib "kernel32" () As Long

Public Function clearHunText(ByVal setText As String)
On Error Resume Next
    
    Dim newText As String
    
    newText = setText
    newText = LCase(newText)
    newText = Replace(newText, "á", "a")
    newText = Replace(newText, "é", "e")
    newText = Replace(newText, "í", "i")
    newText = Replace(newText, "ó", "o")
    newText = Replace(newText, "ö", "o")
    newText = Replace(newText, "õ", "o")
    newText = Replace(newText, "ú", "u")
    newText = Replace(newText, "ü", "u")
    newText = Replace(newText, "û", "u")
    clearHunText = newText
    
End Function

Public Function makeSimpleFile(ByVal inFileName As String) As String
On Error GoTo ErrorHandler
    
    Dim outFileName As String
    
    outFileName = clearHunText(inFileName)
    outFileName = Replace$(outFileName, "'", "")
    outFileName = Replace$(outFileName, "/", "")
    outFileName = Replace$(outFileName, "--", "-")
    outFileName = Replace$(outFileName, ".", "")
    outFileName = Replace$(outFileName, ",", "")
    outFileName = Replace$(outFileName, "+", " ")
    outFileName = Replace$(outFileName, ";", "")
    outFileName = Replace$(outFileName, "!", "")
    outFileName = Replace$(outFileName, "?", "")
    outFileName = Replace$(outFileName, "&", "_")
    
    makeSimpleFile = Trim(outFileName)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "makeSimpleFile " & Err.Number & "  " & Err.Description)
End Function

Public Sub setFlexRecordset_Playlist(query As String, grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    ' check frm42netdatabase.conSQLplaylist
    If checkSQLDatabase("playlist") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLPlaylist, adOpenStatic, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        Set grid.DataSource = rs
    Else
        grid.Clear
        grid.Rows = 2
    End If
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setFlexRecordset_Playlist: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
    CloseConnection "playlist", False
End Sub

Public Sub copyFile(caller As String, ByVal sourceFile As String, ByVal targetFile As String)
On Error GoTo ErrorHandler
    
    Dim fso
    Dim targetPath As String
    
    'If sFileExist2(sourceFile) = False Then Exit Sub
    'targetPath = ExtractPath(targetFile) & "\"
    'Call MakeSureDirectoryPathExists(targetPath)
    
    'If sFileExist2(targetFile) = True Then
        'Call removeFileAttr(targetFile)
        'Kill (targetFile) 'checks if destination file exists. if it does, delete it
    'End If
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.copyFile sourceFile, targetFile
    
    Set fso = Nothing
    
Exit Sub
ErrorHandler:
    Set fso = Nothing
    Call ErrorLogWrite("ERR", "copyFile: " & " " & caller & " " & Err.Number & " " & Err.Description & " " & Erl & "  " & sourceFile & " -> " & targetFile)
End Sub


' check if form is loaded
Public Function FormCount(ByVal frmName As String) As Long
    Dim frm As Form
    On Error Resume Next

    For Each frm In Forms
        If StrComp(frm.name, frmName, vbTextCompare) = 0 Then
            FormCount = FormCount + 1
        End If
    Next
End Function


Public Sub removeFileAttr(FileName As String)
On Error GoTo ErrorHandler

On Error Resume Next
    Dim fs As Variant, f As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set f = fs.GetFile(FileName)
    f.Attributes = f.Attributes - (f.Attributes And (vbReadOnly + vbArchive))
    Set fs = Nothing
    Set f = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "removeFileAttr" & Err.Number)
End Sub

Public Function setTextFieldNotNull(selText As String) As String
On Error GoTo ErrorHandler
    
    If Len(selText) > 0 Then
        setTextFieldNotNull = Replace(selText, "'", "chr(39)")
    Else
        setTextFieldNotNull = " "
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setTextFieldNotNull: " & Err.Number)
End Function

Public Function getCheckBoxValue(chb As CheckBox) As Integer
On Error GoTo ErrorHandler
    
    With chb
        If .value = vbChecked Then
            getCheckBoxValue = 1
        Else: getCheckBoxValue = 0
        End If
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getCheckBoxValue: " & Err.Number)
    getCheckBoxValue = 0
End Function

Public Function getCheckBoxValueInverse(chb As CheckBox) As Integer
On Error GoTo ErrorHandler
    
    With chb
    Debug.Print ("CheckBox: " & chb.value & " / " & chb.name)
    
        If .value = vbChecked Then
            getCheckBoxValueInverse = 0
        Else: getCheckBoxValueInverse = 1
        End If
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getCheckBoxValueInverse: " & Err.Number)
    getCheckBoxValueInverse = 1
End Function

Public Sub setCheckBoxValue(chb As CheckBox, chbValue As Integer)
On Error GoTo ErrorHandler
    
    With chb
        If chbValue = 1 Then
            .value = vbChecked
        Else: .value = vbUnchecked
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCheckBoxValue: " & Err.Number)
End Sub

Public Sub setCheckBoxValueInverse(chb As CheckBox, chbValue As Integer)
On Error GoTo ErrorHandler
    
    With chb
        If chbValue = 1 Then
            .value = vbUnchecked
        Else: .value = vbChecked
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCheckBoxValueInverse: " & Err.Number)
End Sub

' Search a control's ItemData property for the
' indicated ID. If found select the item.
Public Sub SelectItemData(ctl As Control, ID)
On Error GoTo ErrorHandler
    Dim nCnt As Long

    If TypeName(ctl) = "ComboBox" Or TypeName(ctl) = "ListBox" Then
        For nCnt = 0 To ctl.ListCount - 1
            If ctl.ItemData(nCnt) = ID Then
                ctl.ListIndex = nCnt
                Exit For
            End If
        Next
        
        If nCnt = ctl.ListCount Then ctl.ListIndex = -1
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectItemData: " & Err.Number)
End Sub

Public Function checkNumeric(checkValue As Variant) As Long
On Error GoTo ErrorHandler
    
    If IsNumeric(checkValue) Then
        checkNumeric = checkValue
    Else: checkNumeric = 0
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkNumeric: " & Err.Number)
    checkNumeric = 0
End Function

Public Function checkLongNumeric(checkValue As Variant) As Long
On Error GoTo ErrorHandler
    
    If IsNumeric(checkValue) Then
        checkLongNumeric = CLng(checkValue)
    Else: checkLongNumeric = 0
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkLongNumeric: " & Err.Number)
    checkLongNumeric = 0
End Function

Public Function IsControlInArray(CtrlArray As Variant, Index As Integer) As Boolean
   On Error Resume Next
   Dim X As String
   X = CtrlArray(Index).name
   If Err.Number = 0 Then IsControlInArray = True
End Function

Function getAvailableElement(ctlArr() As Variant, intIndex As Long) As String
On Error GoTo errHandeler

    Dim X As String
    X = ctlArr(intIndex)
    getAvailableElement = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElement = ""
    Resume Exiting
End Function

Function getAvailableElementString(ctlArr() As String, intIndex As Long) As String
On Error GoTo errHandeler

    Dim X As String
    X = ctlArr(intIndex)
    getAvailableElementString = "" & X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementString = ""
    Resume Exiting
End Function

Function getAvailableElementStringWithMinus(ctlArr() As String, intIndex As Long) As String
On Error GoTo errHandeler

    Dim X As String
    X = ctlArr(intIndex)
    getAvailableElementStringWithMinus = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementStringWithMinus = "-"
    Resume Exiting
End Function

Function getAvailableElementLong(ctlArr() As Long, intIndex As Long) As Long
On Error GoTo errHandeler

    Dim X As Long
    X = ctlArr(intIndex)
    getAvailableElementLong = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementLong = 0
    Resume Exiting
End Function

Function getAvailableElementInteger(ctlArr() As Integer, intIndex As Long) As Long
On Error GoTo errHandeler

    Dim X As Long
    X = ctlArr(intIndex)
    getAvailableElementInteger = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementInteger = 0
    Resume Exiting
End Function

Function getAvailableElementBoolean(ctlArr() As Boolean, intIndex As Long) As Boolean
On Error GoTo errHandeler

    Dim X As Boolean
    X = ctlArr(intIndex)
    getAvailableElementBoolean = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementBoolean = False
    Resume Exiting
End Function

'Function getAvailableElementLongLong(ctlArr() As Long, intIndex As Long) As Long
'On Error GoTo errHandeler
'
'    Dim X As Long
'    X = ctlArr(intIndex)
'    getAvailableElementLongLong = X
'
'Exiting:
'    Exit Function
'errHandeler:
'    getAvailableElementLongLong = 0
'    Resume Exiting
'End Function

'Function NormalToUnix(d1 As Date)
'On Error GoTo errHandeler
'
'    Dim d2 As Date
'    Dim ssv As Long
'    d2 = "1/1/70 12:00:00 AM"
'    ssv = (d1 - d2) * 24 * 3600
'
'    ' date correction
'    ssv = ssv - 7200
'    NormalToUnix = ssv
'
'Exiting:
'    Exit Function
'errHandeler:
'    NormalToUnix = ""
'    Resume Exiting
'End Function
'
'Function UnixToNormal(dVar As Long) As String
'On Error GoTo errHandeler
'
'   Dim UnixDate As Long
'   Dim VBDate As Date
'   Dim timeZone As Long
'
'   timeZone = 2  'your timezone (taking in consideration daylight savings)
'   UnixDate = dVar + 3600 * timeZone
'   VBDate = DateAdd("s", UnixDate, #1/1/1970#)
'   UnixToNormal = Format$(VBDate, "yyyy-mm-dd hh:mm:ss")
'
'Exiting:
'    Exit Function
'errHandeler:
'    UnixToNormal = ""
'    Resume Exiting
'End Function


