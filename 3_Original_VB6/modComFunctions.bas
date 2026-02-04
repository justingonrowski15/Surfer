Attribute VB_Name = "modComFunctions"
Option Explicit

Public Function checkAndShowFileExistence(fileName As String) As String
On Error Resume Next
    
    If sFileExist(fileName) = True Then
        checkAndShowFileExistence = fileName
    Else
        checkAndShowFileExistence = sysCaptions_common_expression(151) & "!!! " & fileName
    End If
End Function

Public Function checkAndShowDirExistence(dirName As String) As String
On Error Resume Next
    
    If DirExists(dirName) = True Then
        checkAndShowDirExistence = dirName
    Else
        checkAndShowDirExistence = sysCaptions_common_expression(151) & "!!! " & dirName
    End If
End Function

Public Function clearHunText(setText As String)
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

Public Function clearNumber(checkedNumber As Variant)
On Error Resume Next
    If VarType(checkedNumber) = 1 Then
       clearNumber = 0
    Else
       clearNumber = checkedNumber
    End If
End Function

Public Function LimitTextLength(text As String, length As Integer)
On Error Resume Next
    
    text = Trim(text)
    LimitTextLength = Left(text, length)
End Function

Public Sub SetFormPosition(whichForm As Form, Left As Integer, Top As Integer, width As Long, height As Integer)
On Error Resume Next
    
    whichForm.Left = Left
    whichForm.Top = Top
    whichForm.width = width
    whichForm.height = height
End Sub

'-------------------------
'some useful functions :)
'-------------------------
' check if form is loaded
Public Function FormCount(ByVal frmName As String) As Long
    Dim FRM As Form
    On Error Resume Next

    For Each FRM In Forms
        If StrComp(FRM.name, frmName, vbTextCompare) = 0 Then
            FormCount = FormCount + 1
        End If
    Next
End Function


Public Sub se(text As String)
    MsgBox (text)
    Exit Sub
End Sub

Public Function clearText(text As Variant, limit As Integer)
On Error Resume Next

    If VarType(text) = 1 Then
       clearText = " "
    Else
       clearText = Left(Replace(text, "'", "chr(39)"), limit)
    End If
End Function


Public Function messageBox42(theMessage As String, MessageType As String) As Integer
On Error GoTo ErrorHandler
    
    messageBox42 = MsgBox(theMessage, MessageType, defApplicationName)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "messageBox42" & Err.Number)
End Function

Public Sub removeFileAttr(fileName As String)
On Error GoTo ErrorHandler

On Error Resume Next
    Dim fs As Variant, f As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set f = fs.GetFile(fileName)
    f.Attributes = f.Attributes - (f.Attributes And (vbReadOnly + vbArchive))
    Set fs = Nothing
    Set f = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "removeFileAttr" & Err.Number)
End Sub

Public Sub forceDeleteFile(fileName As String)
On Error GoTo ErrorHandler

On Error Resume Next
    Dim fs As Variant, f As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set f = fs.GetFile(fileName)
    f.DeleteFile , True
    Set fs = Nothing
    Set f = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "forceDeleteFile" & Err.Number)
End Sub

Public Sub DataGetCBO(rsMyRS, cboBox As Object, ID As String, title As String)
On Error GoTo ErrorHandler
    
    If Not rsMyRS.EOF Then rsMyRS.MoveFirst
    Do While Not rsMyRS.EOF
        If IsNull(rsMyRS(title)) Then
        
        Else
            cboBox.AddItem rsMyRS(title)
            cboBox.ItemData(cboBox.newIndex) = rsMyRS(ID)
        End If
        rsMyRS.MoveNext
    Loop

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetCBO: flag" & Err.Number)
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

' same as SelectItemData, but as function
Public Function GetItemData(ctl As Control, ID)
On Error GoTo ErrorHandler
    
    Dim nCnt As Long

    If TypeName(ctl) = "ComboBox" Or TypeName(ctl) = "ListBox" Then
        For nCnt = 0 To ctl.ListCount - 1
            If ctl.ItemData(nCnt) = ID Then
                ctl.ListIndex = nCnt
                GetItemData = ctl.text
                Exit For
            End If
        Next
        
        If nCnt = ctl.ListCount Then GetItemData = ""
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetItemData: " & Err.Number)
End Function

Public Function check_CBO(cbo As ComboBox, text As String)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    text = UCase(text)
    
    With cbo
        For i = 0 To .ListCount - 1
            If text = UCase(.List(i)) Then
                'Element already in list.
                Exit For
            End If
        Next i
        
        If i = .ListCount Then
            'Element not in list do whatever.
            check_CBO = "no"
        Else
            check_CBO = "yes"
        End If
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "check_CBO: " & Err.Number)
    check_CBO = "no"
End Function

Public Function check_CBO_2(cbo As ComboBox, ByVal text As String) As Boolean
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim str As String
    
    str = UCase(text)
    str = Trim$(str)
    
    With cbo
        For i = 0 To .ListCount - 1
            If str = UCase(.List(i)) Then
                'Element already in list.
                Exit For
            End If
        Next i
        
        If i = .ListCount Then
            'Element not in list do whatever.
            check_CBO_2 = False
        Else
            check_CBO_2 = True
        End If
    End With

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "check_CBO_2: " & Err.Number)
End Function

Public Sub set_CBO(cbo As ComboBox, text As String)
On Error GoTo ErrorHandler
    Dim i As Integer
    
    text = Trim$(UCase(text))
    
    With cbo
        For i = 0 To .ListCount - 1
            If text = Trim(UCase(.List(i))) Then
                .ListIndex = i
                Exit For
            End If
        Next i
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "set_CBO: " & Err.Number)
End Sub

Public Function setCBOListIndex(cbo As ComboBox) As Long
On Error GoTo ErrorHandler
    
    With cbo
        If .ListIndex = -1 Then
            setCBOListIndex = 0
        Else: setCBOListIndex = .ItemData(.ListIndex)
        End If
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCBOListIndex: " & Err.Number)
    setCBOListIndex = 0
End Function

Public Function getCBOListIndex(cbo As ComboBox) As Long
10    On Error GoTo ErrorHandler
          
          Dim i As Long
          Dim checkText As String
          
20        With cbo
30            If .ListIndex <> -1 Then
40                checkText = UCase(Trim(.text))
                  
50                For i = 0 To .ListCount - 1
60                    If UCase(Trim(.List(i))) = checkText Then
70                        getCBOListIndex = .ItemData(i)
80                        Exit Function
90                    End If
100               Next i
110           End If
120       End With

130   Exit Function
ErrorHandler:
140       Call ErrorLogWrite("ERR", "getCBOListIndex: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function


Public Sub listbox_Sort(ByRef lst As ListBox, ByVal bAscending As Boolean)
On Error GoTo ErrorHandler

Dim bMoved As Boolean
Dim nCtr As Integer
Dim strTemp As String

    Do
        bMoved = False
        For nCtr = 0 To lst.ListCount - 2
            If lst.List(nCtr) > lst.List(nCtr + 1) And bAscending _
                Or lst.List(nCtr) < lst.List(nCtr + 1) And Not bAscending Then
                bMoved = True
                strTemp = lst.List(nCtr)
                lst.List(nCtr) = lst.List(nCtr + 1)
                lst.List(nCtr + 1) = strTemp
            End If
        Next
    Loop Until bMoved = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "listbox_Sort: " & Err.Number)
End Sub

Public Function setCheckBox(chb As CheckBox)
On Error GoTo ErrorHandler
    With chb
        If .value = vbChecked Then
            setCheckBox = 1
        Else: setCheckBox = 0
        End If
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCheckBox: " & Err.Number)
    setCheckBox = 0
End Function

Public Function setCheckBoxInverse(chb As CheckBox)
On Error GoTo ErrorHandler
    With chb
        If .value = vbChecked Then
            setCheckBoxInverse = 0
        Else: setCheckBoxInverse = 1
        End If
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCheckBoxInverse: " & Err.Number)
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

Public Function setTextNullValue(textbox As textbox) As Long
On Error GoTo ErrorHandler
    
    With textbox
        If IsNumeric(textbox.text) Then
            setTextNullValue = textbox.text
        Else: setTextNullValue = 0
        End If
    End With

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setTextNullValue: " & Err.Number)
End Function

Public Function IsControlInArray(CtrlArray As Variant, Index As Integer) As Boolean
   On Error Resume Next
   Dim X As String
   X = CtrlArray(Index).name
   If Err.Number = 0 Then IsControlInArray = True
End Function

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

Public Function checkNumericDivision(checkValue As Variant) As Long
    If IsNumeric(checkValue) Then
        checkNumericDivision = checkValue
    Else: checkNumericDivision = 1
    End If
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

Public Function setNullValue(checkValue As Long) As Long
On Error GoTo ErrorHandler
    'With textbox
        If IsNull(checkValue) Then
            setNullValue = 0
        Else: setNullValue = checkValue
        End If
    'End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNullValue: " & Err.Number)
    setNullValue = 0
End Function
    
' prevent store null in string fileds /othervise can cause error : 'invalid use of NULL' by reading recordset
Public Function checkTextNullSetNoData(text As String) As String
On Error GoTo ErrorHandler
    
    If Len(text) = 0 Then
        checkTextNullSetNoData = sysCaptions_common_expression(6)
    Else:
        checkTextNullSetNoData = text
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkTextNullSetNoData: " & Err.Number)
End Function

Public Function checkTextNull(text As String) As String
On Error GoTo ErrorHandler
    
    If Len(text) = 0 Then
        checkTextNull = "-"
    Else:
        checkTextNull = text
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkTextNull: " & Err.Number)
End Function

Public Function isValidYear(selYear As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim intYear As Integer
    intYear = checkNumeric(selYear)
    If intYear > 1900 And intYear < 2600 Then isValidYear = True

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "isValidYear: " & Err.Number)
End Function


'Function getAvailableElement(ctlArr() As Variant, intIndex As Long) As String
'On Error GoTo errHandeler
'
'    Dim X As String
'    X = ctlArr(intIndex)
'    getAvailableElement = X
'
'Exiting:
'    Exit Function
'errHandeler:
'    getAvailableElement = ""
'    Resume Exiting
'End Function

Public Function getAvailableElementString(ctlArr() As String, intIndex As Long) As String
On Error GoTo errHandeler

    Dim X As String
    X = ctlArr(intIndex)
    getAvailableElementString = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementString = ""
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

Function getAvailableElementLongLong(ctlArr() As Long, intIndex As Long) As Long
On Error GoTo errHandeler

    Dim X As Long
    X = ctlArr(intIndex)
    getAvailableElementLongLong = X
    
Exiting:
    Exit Function
errHandeler:
    getAvailableElementLongLong = 0
    Resume Exiting
End Function

