Attribute VB_Name = "modCommon_Internationalisation_Surfer"
Option Explicit

' login
Public sysCaptions_surfer_start(30) As String


' interaction
Public sysCaptions_surfer_warning(40) As String
Public sysCaptions_surfer_question(40) As String
Public sysCaptions_surfer_expression(70) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageSurfer_Hungarian
            setLanguageMetadata_Hungarian
            setLanguageMusicScheduler_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageSurfer_English
            setLanguageMetadata_English
            setLanguageMusicScheduler_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub



Public Sub setLanguageSurfer_English()
On Error GoTo ErrorHandler

'*******************************************************************************
    '*** LOGIN English
    '*******************************************************************************
    ' player load
   
    
    ' sound source
    sysCaptions_surfer_start(1) = "List of performers ..."
    sysCaptions_surfer_start(2) = "List of style ..."
    sysCaptions_surfer_start(3) = "List of category ..."
    sysCaptions_surfer_start(4) = "List of languages ..."
    sysCaptions_surfer_start(5) = "List of tempo ..."
    sysCaptions_surfer_start(6) = "List of publisher ..."
    sysCaptions_surfer_start(7) = "List of authors ..."
    sysCaptions_surfer_start(8) = "List of songs ..."
    sysCaptions_surfer_start(9) = "Wav folders ..."
    sysCaptions_surfer_start(10) = "List of jingles ..."
    sysCaptions_surfer_start(11) = "CLX groups ..."
    sysCaptions_surfer_start(12) = "CLX pictures ..."
    sysCaptions_surfer_start(13) = "CLX RDS ..."
    sysCaptions_surfer_start(14) = "List of CLX ..."
    sysCaptions_surfer_start(15) = "List of voices ..."
    sysCaptions_surfer_start(16) = ""
    sysCaptions_surfer_start(17) = "Closing databases ..."
    sysCaptions_surfer_start(18) = "Loading other settings ..."
    sysCaptions_surfer_start(19) = ""
    sysCaptions_surfer_start(20) = "Starting Surfer ..."
    sysCaptions_surfer_start(21) = "Opening database"
    sysCaptions_surfer_start(22) = "Loading permissions"
    sysCaptions_surfer_start(23) = "Loading Jingle cart"
    sysCaptions_surfer_start(24) = "Loading Voice recorder"
    sysCaptions_surfer_start(25) = "Loading FadeEditor"
    
      
    sysCaptions_surfer_question(0) = ""
    sysCaptions_surfer_question(1) = "Would you like to reset points in selected track?"
    sysCaptions_surfer_question(2) = "Are you sure you want to delete the selected item from FadeEditor?"
    sysCaptions_surfer_question(3) = "Would you like to move dropin to track?"
    sysCaptions_surfer_question(4) = ""
    sysCaptions_surfer_question(5) = ""
    sysCaptions_surfer_question(6) = ""
    sysCaptions_surfer_question(7) = ""
    sysCaptions_surfer_question(8) = ""
    sysCaptions_surfer_question(9) = ""
    sysCaptions_surfer_question(10) = ""
   
    
    '*******************************************************************************
    '*** INTERACTIONS info
    '*******************************************************************************
    sysCaptions_surfer_expression(0) = ""
    sysCaptions_surfer_expression(1) = "Search"
    sysCaptions_surfer_expression(2) = "Advanced search"
    sysCaptions_surfer_expression(3) = "Last modified"
    sysCaptions_surfer_expression(4) = "State"
    sysCaptions_surfer_expression(5) = ""
    
    
    
    sysCaptions_surfer_expression(10) = "only today"
    sysCaptions_surfer_expression(11) = "last" ' utolsó 1000
    sysCaptions_surfer_expression(12) = "title"
    sysCaptions_surfer_expression(13) = "length"
    sysCaptions_surfer_expression(14) = "modify"
    sysCaptions_surfer_expression(15) = "Total"
    sysCaptions_surfer_expression(16) = "item"
    sysCaptions_surfer_expression(17) = "no results"
    
    sysCaptions_surfer_expression(18) = "Folder"
  
    sysCaptions_surfer_expression(20) = "proporc."
    sysCaptions_surfer_expression(21) = "performer"
    sysCaptions_surfer_expression(22) = "song"
    
    sysCaptions_surfer_expression(23) = "min. %(var1) minutes max: %(var2) minutes"
    sysCaptions_surfer_expression(24) = "Rövidítés (max 4)"
    sysCaptions_surfer_expression(25) = "Rövid infóban"
    sysCaptions_surfer_expression(26) = "%(var1). group"
    sysCaptions_surfer_expression(27) = "Type"
    sysCaptions_surfer_expression(28) = "RDS text"
    
   
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSurfer_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Public Sub setLanguageSurfer_Hungarian()
On Error GoTo ErrorHandler
    
    
    
    '*******************************************************************************
    '*** LOGIN Hungarian
    '*******************************************************************************
    
    ' sound source
    sysCaptions_surfer_start(1) = "Elõadók lista ..."
    sysCaptions_surfer_start(2) = "Stílus lista ..."
    sysCaptions_surfer_start(3) = "Kategória lista ..."
    sysCaptions_surfer_start(4) = "Nyelv lista ..."
    sysCaptions_surfer_start(5) = "Tempó lista ..."
    sysCaptions_surfer_start(6) = "Kiadó lista ..."
    sysCaptions_surfer_start(7) = "Szerzõ lista ..."
    sysCaptions_surfer_start(8) = "Dal lista ..."
    sysCaptions_surfer_start(9) = "Mp3 mappák ..."
    sysCaptions_surfer_start(10) = "Szignál lista ..."
    sysCaptions_surfer_start(11) = "CLX kategóriák ..."
    sysCaptions_surfer_start(12) = "CLX képek ..."
    sysCaptions_surfer_start(13) = "CLX RDS ..."
    sysCaptions_surfer_start(14) = "CLX lista ..."
    sysCaptions_surfer_start(15) = "Voice lista ..."
    sysCaptions_surfer_start(16) = ""
    ' back to player load
    sysCaptions_surfer_start(17) = "Adatbázisok lezárása ..."
    sysCaptions_surfer_start(18) = "Egyéb beállítások lekérdezése ..."
    sysCaptions_surfer_start(19) = ""
    
    sysCaptions_surfer_start(20) = "Program indítása ..."
    
    sysCaptions_surfer_start(21) = "Adatbázisok beolvasása"
    sysCaptions_surfer_start(22) = "Jogosultságok lekérdezése"
    
    sysCaptions_surfer_start(23) = "Jingle cart betöltése"
    sysCaptions_surfer_start(24) = "Voice recorder betöltése"
    sysCaptions_surfer_start(25) = "FadeEditor betöltése"
    
     
    '*******************************************************************************
    '*** INTERACTIONS question Hungarian
    '*******************************************************************************
    sysCaptions_surfer_warning(0) = ""
    sysCaptions_surfer_warning(1) = ""
    sysCaptions_surfer_warning(2) = ""
    sysCaptions_surfer_warning(3) = "Ehhez a mûvelethez törölje a meglévõ kihalkítási pontokat a track2-hez tartozó intervallumban"
    sysCaptions_surfer_warning(4) = "Ehhez a mûvelethez törölje a meglévõ kihalkítási pontokat a dropIn-hez tartozó intervallumban"
    sysCaptions_surfer_warning(5) = "Mozgatáshoz kapcsolja ki a loop-ot!"
    sysCaptions_surfer_warning(6) = "A TRACK1-t nem lehet lecserélni!"
    sysCaptions_surfer_warning(7) = ""
    sysCaptions_surfer_warning(8) = "Szerkesztéshez kapcsolja ki a loop-ot!"
    sysCaptions_surfer_warning(9) = "A dropIn a tartományon kívül van!"
    sysCaptions_surfer_warning(10) = "CLX alá nem helyezhetõ dropIn!"
    sysCaptions_surfer_warning(11) = "Törléshez kapcsolja ki a loop-ot!"
    sysCaptions_surfer_warning(12) = "TRACK1 nem törölhetõ"
    
    '*******************************************************************************
    '*** INTERACTIONS question Hungarian
    '*******************************************************************************
    sysCaptions_surfer_question(0) = ""
    sysCaptions_surfer_question(1) = "Alaphelyzetre állítja a halkítási pontokat?"
    sysCaptions_surfer_question(2) = "Biztos törli a keverõablakból?"
    sysCaptions_surfer_question(3) = "Áthelyezi a track-be?"
    sysCaptions_surfer_question(4) = ""
    sysCaptions_surfer_question(5) = ""
    sysCaptions_surfer_question(6) = ""
    sysCaptions_surfer_question(7) = ""
    sysCaptions_surfer_question(8) = ""
    sysCaptions_surfer_question(9) = ""
    sysCaptions_surfer_question(10) = ""
    
    '*******************************************************************************
    '*** INTERACTIONS info Hungarian
    '*******************************************************************************
    sysCaptions_surfer_expression(0) = ""
    sysCaptions_surfer_expression(1) = "Keresés"
    sysCaptions_surfer_expression(2) = "Részletes keresõ"
    sysCaptions_surfer_expression(3) = "Utolsó módosítás"
    sysCaptions_surfer_expression(4) = "Státusz"
    sysCaptions_surfer_expression(5) = ""
    
    
    
    sysCaptions_surfer_expression(10) = "csak mai"
    sysCaptions_surfer_expression(11) = "utolsó" ' utolsó 1000
    sysCaptions_surfer_expression(12) = "cím"
    sysCaptions_surfer_expression(13) = "hossz"
    sysCaptions_surfer_expression(14) = "módosítás"
    sysCaptions_surfer_expression(15) = "Összesen"
    sysCaptions_surfer_expression(16) = "tétel"
    sysCaptions_surfer_expression(17) = "Nincs találat"
    
    sysCaptions_surfer_expression(18) = "Mappa"
    
  
    sysCaptions_surfer_expression(20) = "arány"
    sysCaptions_surfer_expression(21) = "elõadó"
    sysCaptions_surfer_expression(22) = "dal"
    
    sysCaptions_surfer_expression(23) = "min. %(var1) perc max: %(var2) perc"
    sysCaptions_surfer_expression(24) = "Rövidítés (max 4)"
    sysCaptions_surfer_expression(25) = "Rövid infóban"
    sysCaptions_surfer_expression(26) = "%(var1). csoport"
    sysCaptions_surfer_expression(27) = "Típus"
    sysCaptions_surfer_expression(28) = "RDS szöveg"
    
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSurfer_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsSoundBrowserInSurfer()
On Error GoTo ErrorHandler
    
    With frm42SoundBrowser
           
        .optInfoIs(0).Caption = sysCaptions_common_expression(121) '"Mûsorlista info"
        .optInfoIs(1).Caption = sysCaptions_common_expression(122) '"Üres hely"
        .optInfoIs(2).Caption = sysCaptions_common_expression(131) '"SwitchOut parancs"
        .optInfoIs(3).Caption = sysCaptions_common_expression(149)
        
        .lblSourceInfoTitle.Caption = sysCaptions_common_metadata(61)
        .lblSourceInfoLength.Caption = sysCaptions_surfer_expression(13)
        .lblSourceInfoNetUrl.Caption = sysCaptions_common_expression(150)
        
        '.optInfoSwitchOutCommand(0).Caption = sysCaptions_common_expression(123)    'record start
        '.optInfoSwitchOutCommand(1).Caption = sysCaptions_common_expression(124) 'record end
        
        '.optInfoSwitchOutCommand(2).Caption = "(SER) " & sysCaptions_common_expression(125) '"Soros Local start"
        '.optInfoSwitchOutCommand(3).Caption = "(SER) " & sysCaptions_common_expression(126) '"Soros Local end"
        
        ' not available from info (info is not played)
        '.optInfoSwitchOutCommand(8).Caption = "(SW) Playlist Local start - MASTER"
        '.optInfoSwitchOutCommand(9).Caption = "(SW) Playlist Local end - MASTER"
        
        '.optInfoSwitchOutCommand(4).Caption = "(PS) Playlist Local start - SLAVE"
        '.optInfoSwitchOutCommand(5).Caption = "(PS) Playlist Local end - SLAVE"
        
        '.optInfoSwitchOutCommand(6).Caption = "(WS) Wall Local start - SLAVE"
        '.optInfoSwitchOutCommand(7).Caption = "(WS) Wall Local end - SLAVE"
        
        .lblSourceInfoTextLength.Caption = "0/200" & sysCaptions_common_expression(120)
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsSoundBrowserInSurfer: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCaptions_SoundBrowserAccordingToSettings(ByVal callerForm As Form)
On Error GoTo ErrorHandler
    
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCaptions_SoundBrowserAccordingToSettings: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCaptions_SoundBrowser(ByVal callerForm As Form)
On Error GoTo ErrorHandler

    With callerForm
        .btnSoundBrowser(0).Caption = sysCaptions_common_expression(30)
        .btnSoundBrowser(1).Caption = sysCaptions_common_expression(32) 'mp3
        .btnSoundBrowser(2).Caption = sysCaptions_common_expression(31) 'szignál
        .btnSoundBrowser(3).Caption = sysCaptions_common_expression(33)
        .btnSoundBrowser(4).Caption = sysCaptions_common_expression(34)
        .btnSoundBrowser(5).Caption = sysCaptions_common_expression(35)
        
        If Len(sysCaptions_surfer_expression(21)) < 8 Then
            .btnInfoNew(0).Caption = sysCaptions_surfer_expression(21) ' performer elõadó
        Else
            .btnInfoNew(0).Caption = Left$(sysCaptions_surfer_expression(21), 7) & "." ' performer elõadó
        End If
        
        .btnInfoNew(1).Caption = sysCaptions_surfer_expression(22)
        
        
        .btnInfoNew(9).Caption = sysCaptions_surfer_expression(1) ' "Keresés"
        .btnInfoNew(10).Caption = sysCaptions_surfer_expression(2) ' "Részletes keresõ"
        
        
    
        
        ' OK, cancel
        .cmdQuestion(1).Caption = sysCaptions_common_expression(17) ' MÉGSEM
        
        
      
        '
        .lblBrowserInfo_Small(9).Caption = sysCaptions_surfer_expression(21) ' elõadó
        .lblBrowserInfo_Small(0).Caption = sysCaptions_surfer_expression(12)
        .lblBrowserInfo_Small(1).Caption = sysCaptions_surfer_expression(13) ' "hossz"
        .lblBrowserInfo_Small(2).Caption = sysCaptions_surfer_expression(14)
        
        .lblBrowserInfo_Small(3).Caption = sysCaptions_surfer_expression(12) 'név
        .lblBrowserInfo_Small(4).Caption = sysCaptions_surfer_expression(13) 'hossz
        
        .lblBrowserInfo_Small(10).Caption = sysCaptions_surfer_expression(21) ' elõadó

        
        
        ' wavs
        .chkOnlyTodays(1).Caption = sysCaptions_surfer_expression(10)   ' only todays
        .chkOnlyTodays(4).Caption = sysCaptions_surfer_expression(10)   ' only todays
        .chkOnlyTodays(5).Caption = sysCaptions_surfer_expression(11) & " 1000"   ' last ... 1000
        
        ' category
        .lblSongDataLabel(9).Caption = sysCaptions_common_metadata(66) ' "Verzió"
        .lblSongDataLabel(10).Caption = sysCaptions_common_metadata(124) ' "Rövid infó"
        .lblSongDataLabel(2).Caption = sysCaptions_common_metadata(233) ' Szerzõ
        .lblSongDataLabel(3).Caption = sysCaptions_common_metadata(103) ' "Kiadó"
        .lblSongDataLabel(4).Caption = sysCaptions_common_metadata(70) ' "Kategória"
        .lblSongDataLabel(5).Caption = sysCaptions_common_metadata(76) ' "Style"
        .lblSongDataLabel(6).Caption = sysCaptions_common_metadata(128) ' "Tempo"
        .lblSongDataLabel(7).Caption = sysCaptions_common_metadata(77) ' "Language"
        
        .lblSongDataLabel(11).Caption = sysCaptions_common_metadata(62) ' "Fordított cím"
        .lblSongDataLabel(12).Caption = sysCaptions_common_metadata(63) ' "Alternatív cím"
        .lblSongDataLabel(13).Caption = sysCaptions_common_metadata(64) ' "Tétel cím"
      
        '
'        .lblCategoryDataLabel(0).Caption =
'        .lblCategoryDataLabel(1).Caption =
'        .lblCategoryDataLabel(2).Caption =
'        .lblCategoryDataLabel(3).Caption =
'        .lblCategoryDataLabel(4).Caption =
'        .lblCategoryDataLabel(5).Caption =
'        .lblCategoryDataLabel(6).Caption =
'        .lblCategoryDataLabel(7).Caption =
'        .lblCategoryDataLabel(8).Caption =
'        .lblCategoryDataLabel(9).Caption =
        
        
        
        ' fadeeditor
        .chkPreserveZoomRatio.Caption = sysCaptions_surfer_expression(20)
        
        
    End With
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCaptions_SoundBrowser: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Surfer()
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
                
                Case "srf_sta"
                    If thisID <= UBound(sysCaptions_surfer_start) Then sysCaptions_surfer_start(thisID) = xmlLanguageArray_Text(i)
                
                Case "srf_wrn"
                    If thisID <= UBound(sysCaptions_surfer_warning) Then sysCaptions_surfer_warning(thisID) = xmlLanguageArray_Text(i)
             
                Case "srf_qst"
                    If thisID <= UBound(sysCaptions_surfer_question) Then sysCaptions_surfer_question(thisID) = xmlLanguageArray_Text(i)

                Case "srf_exp"
                    If thisID <= UBound(sysCaptions_surfer_expression) Then sysCaptions_surfer_expression(thisID) = xmlLanguageArray_Text(i)

            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Common: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
