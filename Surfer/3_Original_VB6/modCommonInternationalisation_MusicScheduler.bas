Attribute VB_Name = "modCommonInternationalisation_MusicScheduler"
Option Explicit


Public sysMessages_selector_warning(20) As String
Public sysMessages_selector_question(10) As String
Public sysCaptions_selector_expression(30) As String

'Public Sub setLanguage(index As Integer)
'On Error GoTo ErrorHandler
'
'    Select Case index
'        Case 0
'            setLanguageCommon_Hungarian
'            setLanguageMusicScheduler_Hungarian
'            setLanguageMetadata_Hungarian
'            setLanguagePermissions_Hungarian
'
'        Case Else
'            setLanguageCommon_English
'            setLanguageMusicScheduler_English
'            setLanguageMetadata_English
'            setLanguagePermissions_English
'    End Select
'
'ExitFromSub:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
'    Resume ExitFromSub
'End Sub

Public Sub setLanguageMusicScheduler_English()
On Error GoTo ErrorHandler
          
 
     
    '*******************************************************************************
    '*** INTERACTION question English
    '*******************************************************************************
    sysMessages_selector_warning(0) = "MusicScheduler is already running !"
    sysMessages_selector_warning(1) = "Please select Style!"
    sysMessages_selector_warning(2) = "Please select tempo"
    sysMessages_selector_warning(3) = "Please select Language"
    sysMessages_selector_warning(4) = "Please select FIT value (1-10)"
    sysMessages_selector_warning(5) = "Please load or create new music structure!"
    sysMessages_selector_warning(6) = "Can't find PlaylistEditor!"
    sysMessages_selector_warning(7) = "Can't find PlaylistEditor receiver."
    sysMessages_selector_warning(8) = "Invalid radio data"
    sysMessages_selector_warning(9) = "Can't play song!"
    sysMessages_selector_warning(10) = "Please add a title to music structure!"
    sysMessages_selector_warning(11) = "Please choose the music structure!"
    sysMessages_selector_warning(12) = "Please specify: is this song available in Player (Yes/No)"
    sysMessages_selector_warning(13) = "Please specify: is this song enabled in automatic scheduling (Yes/No)"
    sysMessages_selector_warning(14) = "Please select category"
    sysMessages_selector_warning(15) = "Please load or create new music structure!"
    sysMessages_selector_warning(16) = "You must save actual clock structure first!"
    sysMessages_selector_warning(17) = "Please select one or more songs!" & vbNewLine & "CTRL + items in list"
    
    sysMessages_selector_warning(18) = "Missing values in music scheduler!"
    sysMessages_selector_warning(19) = "Song position: "
    
    '*******************************************************************************
    '*** INTERACTION question English
    '*******************************************************************************
    sysMessages_selector_question(0) = "Do You want to delete jingle group from selected clock?"
    sysMessages_selector_question(1) = "The structure already exists. Do you want to overwrite it?"
    sysMessages_selector_question(2) = "Do You want to delete music structure?"
    sysMessages_selector_question(3) = "Do You want to change songs selected songs data?"
    sysMessages_selector_question(4) = "Do You want to delete selected jingles from group?"
    sysMessages_selector_question(5) = "Do You want to delete selected songs from HIT category?"
    sysMessages_selector_question(6) = "Do You want to remove selected songs from database?"
    
    '*******************************************************************************
    '*** expression
    '*******************************************************************************
    sysCaptions_selector_expression(1) = "Exporting %(var1).th clock"
    sysCaptions_selector_expression(2) = "Clocks"
    sysCaptions_selector_expression(3) = "Category settings"
    sysCaptions_selector_expression(4) = "Grouping - songs"
    sysCaptions_selector_expression(5) = "Grouping - jingles"
    
    ' creating/loading structures
    sysCaptions_selector_expression(6) = "Create new music structure"
    sysCaptions_selector_expression(7) = "Structures:"
    sysCaptions_selector_expression(8) = "Save music structure"
    sysCaptions_selector_expression(9) = "Save music structure as ..."
    sysCaptions_selector_expression(10) = "Load music structure"
    sysCaptions_selector_expression(11) = "Please select music structure: "
    sysCaptions_selector_expression(12) = "(%var1). clock"
    
    sysCaptions_selector_expression(13) = "Song max. frequency"
    sysCaptions_selector_expression(14) = "Performer max. frequency"
    sysCaptions_selector_expression(15) = "Deviation from yesterday"
    sysCaptions_selector_expression(16) = "Abbrev."
    sysCaptions_selector_expression(17) = "*Szignálok az órában"
    sysCaptions_selector_expression(18) = "cnt"
    
    sysCaptions_selector_expression(19) = "not in Player"
    sysCaptions_selector_expression(20) = "SELECTED: "
    sysCaptions_selector_expression(21) = "Automatic selection"
    sysCaptions_selector_expression(22) = "Not in automatic selection"

    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMusicScheduler_English: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageMusicScheduler_Hungarian()
On Error GoTo ErrorHandler
         
    '*******************************************************************************
    '*** INTERACTION question hungarian
    '*******************************************************************************
    sysMessages_selector_warning(0) = "Már fut a program!"
    sysMessages_selector_warning(1) = "Válassza ki a stílust"
    sysMessages_selector_warning(2) = "Válassza ki a tempót"
    sysMessages_selector_warning(3) = "Válassza ki a nyelvet"
    sysMessages_selector_warning(4) = "Válassza ki a FIT értéket (1-10)"
    sysMessages_selector_warning(5) = "Készítsen el vagy töltsön be egy meglévõ struktúrát!"
    sysMessages_selector_warning(6) = "Nem találom a PlaylistEditort!"
    sysMessages_selector_warning(7) = "Nem találom az Editor fogadó felületét."
    sysMessages_selector_warning(8) = "Hibás rádió adatok"
    sysMessages_selector_warning(9) = "A hanganyagot nem sikerül lejátszani!"
    sysMessages_selector_warning(10) = "Nevezze el a struktúrát!"
    sysMessages_selector_warning(11) = "Válasszon a struktúrák közül!"
    sysMessages_selector_warning(12) = "Válassza ki, hogy szerepelhet- a Player listában (Igen/Nem)"
    sysMessages_selector_warning(13) = "Válassza ki, hogy engedélyezett-e (Igen/Nem)"
    sysMessages_selector_warning(14) = "Válasszon ki egy kategóriát"
    sysMessages_selector_warning(16) = "Óraváltás elõtt mentse el az aktuális óra struktúráját!"
    sysMessages_selector_warning(17) = "Válassza ki az változtatni kívánt dalokat!" & vbNewLine & "kiválasztás: CTRL + dal a listában"
    sysMessages_selector_warning(18) = "Hiányosak a beállítások zenei struktúrában"
    sysMessages_selector_warning(19) = "Dal sorrend: "
    
    '*******************************************************************************
    '*** INTERACTION question hungarian
    '*******************************************************************************
    sysMessages_selector_question(0) = "Törli a szignálcsoportot az órából?"
    sysMessages_selector_question(1) = "A megadott néven már létezik struktúra, felülírja?"
    sysMessages_selector_question(2) = "Biztos törli a struktúrát?"
    sysMessages_selector_question(3) = "Biztos megváltoztatja a dalok adatait?"
    sysMessages_selector_question(4) = "Törli a kiválasztott szignálokat a csoportból?"
    sysMessages_selector_question(5) = "Törli a kiválasztott dalokat a kiemelt csoportból?"
    sysMessages_selector_question(6) = "Törli a kiválasztott dalokat az adatbázisból?"
    
    '*******************************************************************************
    '*** expression
    '*******************************************************************************

    sysCaptions_selector_expression(1) = "%(var1). óra struktúra exportálása"
    sysCaptions_selector_expression(2) = "Szempontok"
    sysCaptions_selector_expression(3) = "Kategória beállítások"
    sysCaptions_selector_expression(4) = "Csoportosítás - dalok"
    sysCaptions_selector_expression(5) = "Csoportosítás - szignálok"
    
    ' creating/loading structures
    sysCaptions_selector_expression(6) = "Új zenei struktúra mentése"
    sysCaptions_selector_expression(7) = "A struktúra megnevezése:"
    sysCaptions_selector_expression(8) = "Struktúra mentése"
    sysCaptions_selector_expression(9) = "Struktúra mentése másként"
    sysCaptions_selector_expression(10) = "Struktúra beolvasása"
    sysCaptions_selector_expression(11) = "Válasszon struktúrát: "
    sysCaptions_selector_expression(12) = "(%var1). óra"
    
    sysCaptions_selector_expression(13) = "Dal max. gyakoriság"
    sysCaptions_selector_expression(14) = "Elõadó max. gyako."
    sysCaptions_selector_expression(15) = "Eltérés a tegnapitól"
    sysCaptions_selector_expression(16) = "Rövidítés"
    sysCaptions_selector_expression(17) = "Szignálok az órában"
    sysCaptions_selector_expression(18) = "darab"
    
    sysCaptions_selector_expression(19) = "Tiltás listában"
    
    sysCaptions_selector_expression(20) = "KIVÁLASZTVA: "
    sysCaptions_selector_expression(21) = "Automatikus szerkesztésben"
    sysCaptions_selector_expression(22) = "Nem szerkeszthetõ"
    sysCaptions_selector_expression(23) = ""
    sysCaptions_selector_expression(24) = ""
    
   
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMusicScheduler_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsMusicScheduler()
10    On Error GoTo ErrorHandler

20        With frm42selector
30            .sstSelector.TabCaption(0) = sysCaptions_selector_expression(2)
40            .sstSelector.TabCaption(1) = sysCaptions_selector_expression(3)
50            .sstSelector.TabCaption(2) = sysCaptions_selector_expression(4)
60            .sstSelector.TabCaption(3) = sysCaptions_selector_expression(5)
              
              ' clocks
70            .lblSelectorHead(0).Caption = sysCaptions_common_metadata(70)
80            .lblSelectorHead(1).Caption = sysCaptions_common_metadata(76)
90            .lblSelectorHead(2).Caption = sysCaptions_common_metadata(128)
100           .lblSelectorHead(3).Caption = UCase(sysCaptions_common_metadata(131))
110           .lblSelectorHead(4).Caption = sysCaptions_common_metadata(77)
120           .lblSelectorHead(5).Caption = UCase(sysCaptions_common_metadata(127))
              
130           .lblJingleHead.Caption = sysCaptions_common_expression(31)
              
140           .lblHourSignalGroup.Caption = sysCaptions_common_expression(31)
150           .btnSignalGroups.Caption = sysCaptions_common_metadata(60)
160           .cmdShowCatMatch.Caption = LCase(sysCaptions_common_expression(95))
              '.btnSystem(3).Caption = sysButton_selector_caption(2)
              
              ' category settings
170           .fraCategorySettings.Caption = sysCaptions_selector_expression(3)
180           .lblSongs(3).Caption = sysCaptions_common_metadata(70)
190           .lblSongs(0).Caption = sysCaptions_common_metadata(70)
200           .lblSongs(15).Caption = sysCaptions_selector_expression(16)
210           .lblSongs(14).Caption = sysCaptions_common_expression(96)
220           .lblSongs(1).Caption = sysCaptions_selector_expression(13)
230           .lblSongs(9).Caption = sysCaptions_selector_expression(14)
240           .lblSongs(2).Caption = sysCaptions_selector_expression(15)
              
250           .fraHighCats.Caption = sysCaptions_common_metadata(257)
260           .lblSongs(13).Caption = sysCaptions_common_metadata(70)
270           .lblSongs(12).Caption = sysCaptions_common_metadata(70)
280           .lblSongs(16).Caption = sysCaptions_selector_expression(16)
290           .lblSongs(17).Caption = sysCaptions_common_expression(96)
300           .lblSongs(11).Caption = sysCaptions_selector_expression(13)
310           .lblSongs(10).Caption = sysCaptions_selector_expression(14)
320           .lblSongs(8).Caption = sysCaptions_selector_expression(15)
              
              ' grouping
330           .lblGrouping(0).Caption = LCase(sysCaptions_common_metadata(70))
340           .lblGrouping(1).Caption = LCase(sysCaptions_common_metadata(76))
350           .lblGrouping(2).Caption = LCase(sysCaptions_common_metadata(128))
360           .lblGrouping(3).Caption = LCase(sysCaptions_common_metadata(77))
370           .lblGrouping(4).Caption = LCase(sysCaptions_common_metadata(219))
380           .lblGrouping(5).Caption = LCase(sysCaptions_selector_expression(21))
390           .lblGrouping(6).Caption = LCase(sysCaptions_common_metadata(127))
400           .lblGrouping(7).Caption = LCase(sysCaptions_common_metadata(262))
              '.lblGrouping(0).Caption = ""
              
410           .btnAllRadio.Caption = sysCaptions_common_browser(30)
420           .lblGrouping(8).Caption = sysCaptions_common_metadata(69)
              
              
              
              
430           .btnActReceiver(0).Caption = sysCaptions_common_expression(7)
440           .btnActReceiver(1).Caption = sysCaptions_common_expression(8)
              
450           .btnInListReceiver(0).Caption = sysCaptions_common_expression(7)
460           .btnInListReceiver(1).Caption = sysCaptions_common_expression(8)
              
470           .btnJingleInAutomaticSelection(0).Caption = sysCaptions_common_expression(7)
480           .btnJingleInAutomaticSelection(1).Caption = sysCaptions_common_expression(8)
              
      '        With .cboFreeReceiver
      '            .AddItem sysDisplay_selector_grouping(23)
      '            .AddItem sysDisplay_selector_grouping(24)
      '        End With

490       End With
          
ExitFromSub:
500       Exit Sub
ErrorHandler:
510       Call ErrorLogWrite("ERR", "setCaptionsMusicScheduler: " & Err.Description & " " & Erl)
520       Resume ExitFromSub
End Sub

Public Sub setCaptionsSaveHourStructure()
On Error GoTo ErrorHandler
    
    With frmSaveHourStructure
        .OKButton.Caption = sysCaptions_common_expression(16)  '"OK"
        .CancelButton.Caption = sysCaptions_common_expression(43)   '"Mégsem"
        .btnAllHours.Caption = sysCaptions_common_expression(93)  '"Minden óra"
        .btnNoHours.Caption = sysCaptions_common_expression(94)  '"Törlés"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsSaveHourStructure: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_MusicScheduler()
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
                Case "mus_wrn"
                    If thisID <= UBound(sysMessages_selector_warning) Then sysMessages_selector_warning(thisID) = xmlLanguageArray_Text(i)
                Case "mus_qst"
                    If thisID <= UBound(sysMessages_selector_question) Then sysMessages_selector_question(thisID) = xmlLanguageArray_Text(i)
                Case "mus_exp"
                    If thisID <= UBound(sysCaptions_selector_expression) Then sysCaptions_selector_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_MusicScheduler: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

