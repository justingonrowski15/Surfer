Attribute VB_Name = "modCommon_Internationalisation_StationCheck"
Option Explicit

Public sysCaptions_stationcheck_warning(20) As String
Public sysCaptions_stationcheck_question(10) As String
Public sysCaptions_stationcheck_expression(30) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageStationCheck_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageStationCheck_English
            setLanguageMetadata_English
            setLanguagePermissions_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageStationCheck_English()
On Error GoTo ErrorHandler
    
    sysCaptions_stationcheck_expression(1) = "Auto start"
    sysCaptions_stationcheck_expression(2) = "radio (short)"
    sysCaptions_stationcheck_expression(3) = "radio (full)"
    sysCaptions_stationcheck_expression(4) = "%(var1) minutes"
    sysCaptions_stationcheck_expression(5) = "total: %(var1) G free: %(var2) G %(var3)"
    
    '"total: " & Format(dblTotal / 1024 ^ 3, "0.00") & " G " & _
                        "free: " & Format(dblFree / 1024 ^ 3, "0.00") & " G " & _
                        "  " & Format(dblFree / dblTotal, "percent")
    
    
    
    
    sysCaptions_stationcheck_expression(6) = ""
    sysCaptions_stationcheck_expression(7) = ""
    sysCaptions_stationcheck_expression(8) = ""
    sysCaptions_stationcheck_expression(9) = ""
    
 
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageStationCheck_English: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageStationCheck_Hungarian()
On Error GoTo ErrorHandler
    
    sysCaptions_stationcheck_expression(1) = "Auto indítás"
    sysCaptions_stationcheck_expression(2) = "rádió (röv.)"
    sysCaptions_stationcheck_expression(3) = "rádió (telj.)"
    sysCaptions_stationcheck_expression(4) = "%(var1) perc"
    sysCaptions_stationcheck_expression(5) = "összesen: %(var1) G szabad: %(var2) G %(var3)"
    sysCaptions_stationcheck_expression(6) = ""
    sysCaptions_stationcheck_expression(7) = ""
    sysCaptions_stationcheck_expression(8) = ""
    sysCaptions_stationcheck_expression(9) = ""
    
    sysCaptions_stationcheck_expression(10) = ""
    sysCaptions_stationcheck_expression(11) = ""
    sysCaptions_stationcheck_expression(12) = ""
    sysCaptions_stationcheck_expression(13) = ""
    sysCaptions_stationcheck_expression(14) = ""
    sysCaptions_stationcheck_expression(15) = ""
    sysCaptions_stationcheck_expression(16) = ""
    sysCaptions_stationcheck_expression(17) = ""
    sysCaptions_stationcheck_expression(18) = ""
    sysCaptions_stationcheck_expression(19) = ""
    
     
    sysCaptions_stationcheck_question(0) = ""

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageStationCheck_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsStationCheck1()
On Error GoTo ErrorHandler
    
    With frm42Station1
        .cmdStartRecording.Caption = UCase(sysCaptions_common_expression(102))
        .cmdStopRecording.Caption = UCase(sysCaptions_common_expression(82))
        
        .lblSettings(0).Caption = LCase(sysCaptions_common_expression(98)) '"eszköz"
        .lblSettings(1).Caption = LCase(sysCaptions_common_expression(99)) '"bemenet"
        .lblSettings(2).Caption = LCase(sysCaptions_common_expression(100)) '"formátum"
        .lblSettings(7).Caption = LCase(sysCaptions_common_expression(77)) '"beállítások"
        
        .lblSettings(5).Caption = sysCaptions_stationcheck_expression(2) '"rádió (röv.)"
        .lblSettings(6).Caption = sysCaptions_stationcheck_expression(3) '"rádió (telj.)"
        .lblSettings(4).Caption = LCase(sysCaptions_common_expression(101)) '"intervallum"
        .chkAutoStart.Caption = LCase(sysCaptions_stationcheck_expression(1)) '"auto indítás"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsStationCheck: " & Err.Number)
    Resume ExitFromSub
End Sub
    
Public Sub setCaptionsStationCheck2()
On Error GoTo ErrorHandler
   
    With frm42Station2
        .cmdStartRecording.Caption = UCase(sysCaptions_common_expression(102))
        .cmdStopRecording.Caption = UCase(sysCaptions_common_expression(82))
        
        .lblSettings(0).Caption = LCase(sysCaptions_common_expression(98)) '"eszköz"
        .lblSettings(1).Caption = LCase(sysCaptions_common_expression(99)) '"bemenet"
        .lblSettings(2).Caption = LCase(sysCaptions_common_expression(100)) '"formátum"
        .lblSettings(7).Caption = LCase(sysCaptions_common_expression(77)) '"beállítások"
        
        .lblSettings(5).Caption = sysCaptions_stationcheck_expression(2) '"rádió (röv.)"
        .lblSettings(6).Caption = sysCaptions_stationcheck_expression(3) '"rádió (telj.)"
        .lblSettings(4).Caption = LCase(sysCaptions_common_expression(101)) '"intervallum"
        .chkAutoStart.Caption = LCase(sysCaptions_stationcheck_expression(1)) '"auto indítás"
    End With
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsStationCheck2: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsStationCheck3()
On Error GoTo ErrorHandler
    
    With frm42Station3
        .cmdStartRecording.Caption = UCase(sysCaptions_common_expression(102))
        .cmdStopRecording.Caption = UCase(sysCaptions_common_expression(82))
        
        .lblSettings(0).Caption = LCase(sysCaptions_common_expression(98)) '"eszköz"
        .lblSettings(1).Caption = LCase(sysCaptions_common_expression(99)) '"bemenet"
        .lblSettings(2).Caption = LCase(sysCaptions_common_expression(100)) '"formátum"
        .lblSettings(7).Caption = LCase(sysCaptions_common_expression(77)) '"beállítások"
        
        .lblSettings(5).Caption = sysCaptions_stationcheck_expression(2) '"rádió (röv.)"
        .lblSettings(6).Caption = sysCaptions_stationcheck_expression(3) '"rádió (telj.)"
        .lblSettings(4).Caption = LCase(sysCaptions_common_expression(101)) '"intervallum"
        .chkAutoStart.Caption = LCase(sysCaptions_stationcheck_expression(1)) '"auto indítás"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsStationCheck3: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsStationCheck4()
On Error GoTo ErrorHandler
    
    With frm42Station4
        .cmdStopRecording.Caption = UCase(sysCaptions_common_expression(82))
        
        .lblSettings(0).Caption = LCase(sysCaptions_common_expression(98)) 'sysCaptions_stationcheck(0) '"eszköz"
        .lblSettings(1).Caption = LCase(sysCaptions_common_expression(99)) '"bemenet"
        .lblSettings(2).Caption = LCase(sysCaptions_common_expression(100)) '"formátum"
        .lblSettings(7).Caption = LCase(sysCaptions_common_expression(77)) '"beállítások"
        
        .lblSettings(5).Caption = sysCaptions_stationcheck_expression(2) '"rádió (röv.)"
        .lblSettings(6).Caption = sysCaptions_stationcheck_expression(3) '"rádió (telj.)"
        .lblSettings(4).Caption = LCase(sysCaptions_common_expression(101)) '"intervallum"
        .chkAutoStart.Caption = LCase(sysCaptions_stationcheck_expression(1)) '"auto indítás"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsStationCheck4: " & Err.Number)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_StationCheck()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisKey As String
    Dim thisID As Long
    
    If (Not xmlLanguageArray_ID) = True Then
    
    Else
        For i = LBound(xmlLanguageArray_ID) To UBound(xmlLanguageArray_ID)
            thisKey = Left$(xmlLanguageArray_ID(i), 7)
            thisID = checkNumeric(Mid$(xmlLanguageArray_ID(i), 9, 3))
            
            Select Case thisKey
                Case "sta_wrn"
                    If thisID <= UBound(sysCaptions_stationcheck_warning) Then sysCaptions_stationcheck_warning(thisID) = xmlLanguageArray_Text(i)
                Case "sta_qst"
                    If thisID <= UBound(sysCaptions_stationcheck_question) Then sysCaptions_stationcheck_question(thisID) = xmlLanguageArray_Text(i)
                Case "sta_exp"
                    If thisID <= UBound(sysCaptions_stationcheck_expression) Then sysCaptions_stationcheck_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_StationCheck: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
