Attribute VB_Name = "modCommon_Internationalisation_ImageUploader"
Option Explicit

Public sysCaptions_uploader_log(10) As String


Public sysCaptions_uploader_warning(10) As String
Public sysCaptions_uploader_question(10) As String
Public sysCaptions_uploader_expression(10) As String


Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
    
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
            setLanguageImageUploader_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageMetadata_English
            setLanguagePermissions_English
            setLanguageImageUploader_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageImageUploader_English()
On Error GoTo ErrorHandler
    
    'log
    sysCaptions_uploader_log(1) = "*Célkönyvtár beállítása..."
    sysCaptions_uploader_log(2) = "*Kép feltöltése..."
    sysCaptions_uploader_log(3) = "*FTP csatlakoztatva..."
    sysCaptions_uploader_log(4) = "*Célkönyvtár lekérdezve..."
    sysCaptions_uploader_log(5) = "*Célkönyvtár beállítva..."
    sysCaptions_uploader_log(6) = "*A fájl sikeresen feltöltve"
    sysCaptions_uploader_log(7) = "*Nem sikerült a feltöltés"
    sysCaptions_uploader_log(8) = "*FTP kapcsolat bontva"
    
    ' warning
    sysCaptions_uploader_warning(1) = "*A kép feltöltõ programot nem a News programokból hívta meg\nAdja meg a hír ID-jét"
    sysCaptions_uploader_warning(2) = "*Nincs internet kapcsolat.\nPróbálja meg késõbb a feltöltést"
    
    ' question
    sysCaptions_uploader_question(1) = "*Kép feltöltése az FTP-re: %(var1) \nfájl: %(var2)"
    
    ' expression
    sysCaptions_uploader_expression(1) = "*Kép kiválasztása a hírhez: %(var1) képfájl: %(var2)"
    sysCaptions_uploader_expression(2) = "*ID megadása"
    sysCaptions_uploader_expression(3) = "Upload image"
    sysCaptions_uploader_expression(4) = "New upload"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageImageUploader_English: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageImageUploader_Hungarian()
On Error GoTo ErrorHandler

    'log
    sysCaptions_uploader_log(1) = "Célkönyvtár beállítása..."
    sysCaptions_uploader_log(2) = "Kép feltöltése..."
    sysCaptions_uploader_log(3) = "FTP csatlakoztatva..."
    sysCaptions_uploader_log(4) = "Célkönyvtár lekérdezve..."
    sysCaptions_uploader_log(5) = "Célkönyvtár beállítva..."
    sysCaptions_uploader_log(6) = "A fájl sikeresen feltöltve"
    sysCaptions_uploader_log(7) = "Nem sikerült a feltöltés"
    sysCaptions_uploader_log(8) = "FTP kapcsolat bontva"
    
    ' warning
    sysCaptions_uploader_warning(1) = "A kép feltöltõ programot nem a News programokból hívta meg\nAdja meg a hír ID-jét"
    sysCaptions_uploader_warning(2) = "Nincs internet kapcsolat.\nPróbálja meg késõbb a feltöltést"
    
    ' question
    sysCaptions_uploader_question(1) = "Kép feltöltése az FTP-re: %(var1) \nfájl: %(var2)"
    
    
    ' expression
    sysCaptions_uploader_expression(1) = "Kép kiválasztása a hírhez: %(var1) képfájl: %(var2)"
    sysCaptions_uploader_expression(2) = "ID megadása"
    sysCaptions_uploader_expression(3) = "Kép feltöltése"
    sysCaptions_uploader_expression(4) = "Új feltöltés"
    sysCaptions_uploader_expression(5) = ""
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageImageUploader_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsImageUploader()
On Error GoTo ErrorHandler
    
    With frmBrowser
        .btnSendToFTP.Caption = sysCaptions_uploader_expression(3)
        .btnUploadAgain.Caption = sysCaptions_uploader_expression(4)
        
        .btnCheckPicture.Caption = sysCaptions_common_metadata(49)
        .btnExit.Caption = sysCaptions_common_expression(74)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsImageUploader: " & Err.Number)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_ImageUploader()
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
                Case "upl_log"
                    If thisID <= UBound(sysCaptions_uploader_log) Then sysCaptions_uploader_log(thisID) = xmlLanguageArray_Text(i)
                Case "upl_wrn"
                    If thisID <= UBound(sysCaptions_uploader_warning) Then sysCaptions_uploader_warning(thisID) = xmlLanguageArray_Text(i)
                Case "upl_qst"
                    If thisID <= UBound(sysCaptions_uploader_question) Then sysCaptions_uploader_question(thisID) = xmlLanguageArray_Text(i)
                Case "upl_exp"
                    If thisID <= UBound(sysCaptions_uploader_expression) Then sysCaptions_uploader_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_ImageUploader: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


