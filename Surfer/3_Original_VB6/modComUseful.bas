Attribute VB_Name = "modComUseful"
Option Explicit

'## socket commands ##
' WINSOCK
'  0       sckClosed       connection closed
'  1       sckOpen     open
'  2       sckListening    listening for incoming connections
'  3       sckConnectionPending    connection pending
'  4       sckResolvingHost    resolving remote host name
'  5       sckHostResolved     remote host name successfully resolved
'  6       sckConnecting       connecting to remote host
'  7       sckConnected    connected to remote host
'  8       sckClosing connection Is closing
'  9       sckError    error occured

'## array ##
' ARRAY
'   If (Not rdsCommandArray) = True Then
                  
'   Else

'   Then


'## uniq element in array ##
'Private Sub AddUniqID(ID As Long)
'On Error GoTo ErrorHandler
'
'    Dim newIndex As Integer
'    Dim I As Long
'
'    If (Not adsIDArray) = True Then
'        newIndex = 0
'    Else
'        For I = 0 To UBound(adsIDArray)
'            If getAvailableElementLong(adsIDArray, I) = ID Then
'                Debug.Print "found"
'                Exit Sub
'            End If
'        Next I
'
'        ' not found, increment with 1
'        newIndex = UBound(adsIDArray) + 1
'    End If
'
'    ReDim Preserve adsIDArray(newIndex)
'    adsIDArray(newIndex) = ID
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "AddUniqID: " & " " & Err.Number & " " & Err.Description & " " & Erl)
'End Sub

'## find string ##
'InStr(1, strString, “example”)

'Public Sub importDataFromText(FileName As String, rtfComponent As RichTextBox)
'On Error GoTo ErrorHandler
'
'    Dim selLine As String
'
'    Dim valueInt As Integer
'    Dim valueString As String
'
'    Dim strOut As String
'
'    Open FileName For Input As #1
'
'    Do While Not EOF(1)
'        DoEvents
'        Line Input #1, selLine
'
'        selLine = Trim$(selLine)
'
'        ' case 1
'        'valueInt = CInt(Left(selLine, 4))
'        'valueString = Trim$(Mid$(selLine, 5, 40))
'        'strOut = "defArray_HU_City(" & valueInt & ") = """ & valueString & """"
'
'        ' case 2
'        'valueInt = CInt(Left(selLine, 4))
'        'valueString = Trim$(Mid$(selLine, 41))
'        'strOut = "setDefArray_HU_Region(" & valueInt & ") = """ & valueString & """"
'
'        ' case 3
'        'valueString = Trim$(Left$(selLine, 45))
'        'strOut = "defArray_Country(" & valueInt & ") = """ & valueString & """"
'
'        'valueInt = valueInt + 1
'
'        ' case 4
'        valueInt = CInt(Left(selLine, 4))
'        valueString = Trim$(Mid$(selLine, 5))
'        strOut = "defArray_HU_TEAOR(" & valueInt & ") = """ & valueString & """"
'
'        'AdminWrite rtfComponent, strOut
'
'    Loop 'Wend
'
'    Close #1
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "importDataFromText: " & Err.Number & "  " & Err.Description & " " & Erl)
'End Sub

'Private Sub roundIntervalEndTo100()
'On Error GoTo ErrorHandler
'
'    Dim intervalEnd As Integer
'    Dim rest As Integer
'
'    intervalEnd = lnIntervalEnd.Y1
'
'    rest = intervalEnd Mod 1000
'
'    Me.Caption = rest & " " & lnIntervalEnd.Y1
'
'    lnIntervalEnd.Y1 = lnIntervalEnd.Y1 - rest
'    Me.height = lnIntervalEnd.Y1 + 1140
'    cntIntervalHolder.height = lnIntervalEnd.Y1 + 695
'
'ErrorExiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "intervals: roundIntervalEndTo100: " & Err.Number & "  " & Err.Description)
'    Resume ErrorExiting
'End Sub

