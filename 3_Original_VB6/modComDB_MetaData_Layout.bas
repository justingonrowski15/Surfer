Attribute VB_Name = "modComDB_MetaData_Layout"
Option Explicit

Public defCaptionHeight As Single

Public blnVisibleIfNotSong As Boolean

Public Sub setMetaDataMenuButton(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
     
    With frm42MetaData
        For i = 0 To 8
            If i <> Index Then
                .btnMenu(i).backColor = &H808080
                .btnMenu(i).TextColor = vbWhite
                .pctForm(i).Visible = False
            Else
                .btnMenu(i).backColor = &H80FF&
                .btnMenu(i).TextColor = vbWhite
                .pctForm(i).Visible = True
            End If
        Next i
        
        ' act different if 10th index (trash management) it uses same holder as grouping: pctForm(8)
        Select Case Index
            
            Case 10
                ' show trash management
                .btnMenu(10).backColor = &H80FF&
                .btnMenu(10).TextColor = vbWhite
                .pctForm(8).Visible = True
                
                ' hide categorization
                .btnMenu(11).backColor = &H808080
                .btnMenu(11).TextColor = vbWhite
                
                .pctForm(11).Visible = False
            Case 11
                ' hide trash management
                .btnMenu(10).backColor = &H808080
                .btnMenu(10).TextColor = vbWhite
                .pctForm(8).Visible = False
                
                ' show categorization
                .btnMenu(11).backColor = &H80FF&
                .btnMenu(11).TextColor = vbWhite
                
                .pctForm(11).Visible = True
            
            Case Else
                ' hide trash management
                If Index <> 8 Then
                    .pctForm(8).Visible = False
                End If
                
                .btnMenu(10).backColor = &H808080
                .btnMenu(10).TextColor = vbWhite
                
                ' hide categorization
                .btnMenu(11).backColor = &H808080
                .btnMenu(11).TextColor = vbWhite
                
                .pctForm(11).Visible = False                '
        End Select
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataMenuButton: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setMetaDataLayout_AtStart()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    With frm42MetaData
        For i = 0 To 11
            If i <> 10 Then
                .pctForm(i).Left = .pctMenu.Left + .pctMenu.Width
                .pctForm(i).top = .pctTop.Height
            End If
        Next i
          
        '.fraCategorySettings(0).backColor = &HFFFFFF    'songs
        .fraCategorySettings(1).backColor = &HFFFFFF    'jingles
        .fraCategorySettings(2).backColor = &HFFFFFF    'clx
        '.fraCategorySettings(3).backColor = &HFFFFFF    'voices
        
        .fraCategorySettings(0).Left = 240
        .fraCategorySettings(1).Left = 240
        .fraCategorySettings(2).Left = 240
        '.fraCategorySettings(3).Left = 240
        
        .fraCategorySettings(0).top = 360
        .fraCategorySettings(1).top = 360
        .fraCategorySettings(2).top = 360
        
        .fraCuePoints = 240
        '.fraCategorySettings(3).top = 360
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_AtStart: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setMetaDataCaptions_AtStart()
On Error GoTo ErrorHandler
    
    With frm42MetaData
        .btnFlagButton(0).ToolTipText = sysCaptions_common_expression(30) 'dalok
        .btnFlagButton(1).ToolTipText = sysCaptions_common_expression(31) 'szignálok
        .btnFlagButton(2).ToolTipText = sysCaptions_common_expression(33) 'clx
        .btnFlagButton(3).ToolTipText = sysCaptions_common_expression(34) 'voice
        .btnFlagButton(4).ToolTipText = sysCaptions_common_expression(50) 'reklámok
        
        ' header
        .lblMetaDataHeader_Label(0).Caption = sysCaptions_common_metadata(20)
        .lblMetaDataHeader_Label(1).Caption = sysCaptions_common_metadata(21)
        .lblMetaDataHeader_Label(2).Caption = sysCaptions_common_metadata(22)
        .lblMetaDataHeader_Label(3).Caption = sysCaptions_common_metadata(23)
        .lblMetaDataHeader_Label(4).Caption = sysCaptions_common_metadata(24)
        .lblMetaDataHeader_Label(5).Caption = sysCaptions_common_metadata(25)
        
        ' main buttons
        .btnMenu(0).Caption = sysCaptions_common_metadata(31) ' "Alapadatok"
        .btnMenu(7).Caption = sysCaptions_common_metadata(32) ' "Tulajdonságok"
        
        .btnMenu(1).Caption = sysCaptions_common_metadata(33) ' "Tartalom"
        .btnMenu(2).Caption = sysCaptions_common_metadata(34) ' "MSM"
        .btnMenu(3).Caption = sysCaptions_common_metadata(35) ' "Gyártás"
        .btnMenu(4).Caption = sysCaptions_common_metadata(36) ' Sugárzások
        .btnMenu(5).Caption = sysCaptions_common_metadata(37) ' Kapcsolat
        .btnMenu(6).Caption = sysCaptions_common_metadata(38) ' "Megjegyzés"
        .btnMenu(8).Caption = sysCaptions_common_metadata(39) ' "Kategóriák"
        .btnMenu(9).Caption = sysCaptions_common_metadata(40) ' "Cue pontok"
        .btnMenu(10).Caption = sysCaptions_common_metadata(41) ' "Trash kezelés"
        
        .btnMenu(0).ToolTipText = .btnMenu(0).Caption
        .btnMenu(7).ToolTipText = .btnMenu(7).Caption
        .btnMenu(1).ToolTipText = .btnMenu(1).Caption
        .btnMenu(2).ToolTipText = sysCaptions_common_metadata(45)
        .btnMenu(3).ToolTipText = .btnMenu(3).Caption
        .btnMenu(4).ToolTipText = .btnMenu(4).Caption
        .btnMenu(5).ToolTipText = .btnMenu(5).Caption
        .btnMenu(6).ToolTipText = .btnMenu(6).Caption
        .btnMenu(8).ToolTipText = .btnMenu(8).Caption
        .btnMenu(9).ToolTipText = .btnMenu(9).Caption
        .btnMenu(10).ToolTipText = .btnMenu(10).Caption
        
        ' edit buttons
        .btnVoiceChange.Caption = sysCaptions_common_metadata(55)
        .btnVoiceCancel.Caption = sysCaptions_common_metadata(56)
        .btnVoiceEdit.Caption = sysCaptions_common_metadata(57)
        .btnVoiceSave.Caption = sysCaptions_common_metadata(58)
        .btnVoiceDelete.Caption = sysCaptions_common_metadata(59)
        
        'fields
        '00_basic left
        .lblMetaData_00_Left(0).Caption = sysCaptions_common_metadata(61)
        .lblMetaData_00_Left(5).Caption = sysCaptions_common_metadata(62) ' "Fordított cím"
        .lblMetaData_00_Left(2).Caption = sysCaptions_common_metadata(63) ' "Alternatív cím"
        .lblMetaData_00_Left(6).Caption = sysCaptions_common_metadata(64) ' "Tétel cím"
        .lblMetaData_00_Left(21).Caption = sysCaptions_common_metadata(65) ' "Minõsítés"
        
        .lblMetaData_00_Left(3).Caption = sysCaptions_common_metadata(66) ' "Verzió"
        .lblMetaData_00_Left(13).Caption = sysCaptions_common_metadata(67) ' "Külsõ ID"
        .lblMetaData_00_Left(1).Caption = sysCaptions_common_metadata(68) ' "Ópusz szám"
        
        .lblMetaData_00_Left(22).Caption = sysCaptions_common_metadata(69) ' "Rádió"
        .lblMetaData_00_Left(24).Caption = sysCaptions_common_metadata(75) ' "Zsáner"
        .lblMetaData_00_Left(25).Caption = sysCaptions_common_metadata(76) ' "Stílus"
        .lblMetaData_00_Left(26).Caption = sysCaptions_common_metadata(77) ' "Nyelv"
        
        .lblMetaData_00_Left(27).Caption = sysCaptions_common_metadata(78) ' "Származás"
        .lblMetaData_00_Left(28).Caption = sysCaptions_common_metadata(79) ' "Korhatár"
        .lblMetaData_00_Left(29).Caption = sysCaptions_common_metadata(80) ' "Mttv 83. §"
        .lblMetaData_00_Left(30).Caption = sysCaptions_common_metadata(81) ' "Közszolgálat"
        .lblMetaData_00_Left(31).Caption = sysCaptions_common_metadata(82) ' "Saját gyártás"
        .lblMetaData_00_Left(32).Caption = sysCaptions_common_metadata(83) ' "Mûsorszám típ."
        
        .lblMetaData_03_Left(16).Caption = sysCaptions_common_metadata(84) ' "Hanganyag"
        .lblMetaData_00_Left(9).Caption = sysCaptions_common_metadata(85) ' "Idõtartam"
        .lblMetaData_00_Left(12).Caption = sysCaptions_common_metadata(86) ' "File mérete"
        .lblMetaData_00_Left(10).Caption = sysCaptions_common_metadata(87) ' "Formátum"
        .lblMetaData_00_Left(11).Caption = sysCaptions_common_metadata(88) ' "Elérési útja"
        
        .optClassification(0).Caption = sysCaptions_common_metadata(90) ' "Eredeti"
        .optClassification(1).Caption = sysCaptions_common_metadata(91) ' "Változat"
        .optClassification(2).Caption = sysCaptions_common_metadata(92) ' "Több mûbõl álló mix"
        
        .optOrigin(0).Caption = sysCaptions_common_metadata(94) ' "Magyar"
        .optOrigin(1).Caption = sysCaptions_common_metadata(93) ' "Külföldi"
        
        .optMttv(0).Caption = sysCaptions_common_expression(11) ' Nem
        .optMttv(1).Caption = sysCaptions_common_expression(10) 'Igen
        
        .optOwnProduction(0).Caption = sysCaptions_common_expression(11) ' Nem
        .optOwnProduction(1).Caption = sysCaptions_common_expression(10) ' Igen
        
        '00_basic right
        .lblMetaData_00_Right(0).Caption = sysCaptions_common_metadata(95) ' "Elõadó 1"
        .lblMetaData_00_Right(1).Caption = sysCaptions_common_metadata(96) ' "Elõadó 2"
        .lblMetaData_00_Right(2).Caption = sysCaptions_common_metadata(97) ' "Elõadó 3"
        
        .lblMetaData_00_Right(4).Caption = sysCaptions_common_metadata(98) ' "További"
        .lblMetaData_00_Right(5).Caption = sysCaptions_common_metadata(99) ' "További"
        
        .lblMetaData_00_Right(3).Caption = sysCaptions_common_metadata(100) ' "Elõadás módja"
        .lblMetaData_00_Right(7).Caption = sysCaptions_common_metadata(101) '"Album"
        .lblMetaData_00_Right(8).Caption = sysCaptions_common_metadata(102) 'Track sorszám
        .lblMetaData_00_Right(9).Caption = sysCaptions_common_metadata(103) 'Kiadó
        .lblMetaData_00_Right(10).Caption = sysCaptions_common_metadata(104)  ' "Szerzõ 1"
        .lblMetaData_00_Right(11).Caption = sysCaptions_common_metadata(105) ' "Szerzõ 2"
        .lblMetaData_00_Right(12).Caption = sysCaptions_common_metadata(106) ' "Szerzõ 3"
        
        .lblMetaData_00_Right(14).Caption = sysCaptions_common_metadata(107) ' "További"
        .lblMetaData_00_Right(6).Caption = sysCaptions_common_metadata(108) ' "szerzõk"
        .lblMetaData_00_Right(13).Caption = sysCaptions_common_metadata(109) '"Szerzõ szerepe"
        
        .lblMetaData_00_Middle(0).Caption = sysCaptions_common_metadata(110) ' "Kiadás év/hó."
        
        .lblMetaData_00_Right(15).Caption = sysCaptions_common_metadata(111) ' "Elsõ nap"
        .lblMetaData_00_Right(16).Caption = sysCaptions_common_metadata(112) ' "Utolsó nap"
        .lblMetaData_00_Right(17).Caption = sysCaptions_common_metadata(113) ' "Törlés dátuma"
        
        .btnInSoundLabel(4).Caption = sysCaptions_common_metadata(114)
        .btnInSoundLabel(5).Caption = sysCaptions_common_metadata(114)
        .btnInSoundLabel(6).Caption = sysCaptions_common_metadata(114)
        
        '01_contents left
        .lblMetaData_01_Left(0).Caption = sysCaptions_common_metadata(115) ' "Szöveg"
        .lblMetaData_01_Left(1).Caption = sysCaptions_common_metadata(116) ' "Online kép"
        .lblMetaData_01_Left(2).Caption = sysCaptions_common_metadata(117) ' "Elsõ elõadó"
        .lblMetaData_01_Left(3).Caption = sysCaptions_common_metadata(120) '"Dal/kislemez"
        .lblPicture(0).Caption = sysCaptions_common_metadata(121) ' "nincs kép"
        .lblPicture(1).Caption = sysCaptions_common_metadata(121) ' "nincs kép"
        
        '01_contents right
        .lblMetaData_01_Right(1).Caption = sysCaptions_common_metadata(122) ' "Mûfaj"
        .lblMetaData_01_Right(2).Caption = sysCaptions_common_metadata(123) ' "Tárgyszavak"
        
        .lblMetaData_01_Right(0).Caption = sysCaptions_common_metadata(124) ' "Rövid infó"
        .lblMetaData_01_Right(3).Caption = sysCaptions_common_metadata(125) ' "Leírás"
        
        '07_songs left
        ' songs
        .lblMetaData_07_Left(1).Caption = sysCaptions_common_metadata(126) ' "Kiemelés"
        .lblMetaData_07_Left(14).Caption = sysCaptions_common_metadata(127) ' "Fit"
        .lblMetaData_07_Left(3).Caption = sysCaptions_common_metadata(128) ' "Tempó"
        .lblMetaData_07_Left(4).Caption = sysCaptions_common_metadata(129) ' "Kezdés"
        .lblMetaData_07_Left(5).Caption = sysCaptions_common_metadata(130) ' "Vége"
        .lblMetaData_07_Left(6).Caption = sysCaptions_common_metadata(131) ' "Bpm"
        
        .lblMetaData_07_Left(7).Caption = sysCaptions_common_metadata(156) ' "Cue pontok"
        
        'jingles
        .lblMetaData_07_Left(18).Caption = sysCaptions_common_metadata(129) ' "Kezdés"
        .lblMetaData_07_Left(19).Caption = sysCaptions_common_metadata(130) ' "Vége"
        
        'clx
        .lblMetaData_00_Left(35).Caption = sysCaptions_common_metadata(157) ' "CLX címe"
        .lblMetaData_00_Left(15).Caption = sysCaptions_common_metadata(158) ' "Referenc. hossz"
        
        .lblMetaData_00_Left(4).Caption = sysCaptions_common_metadata(69) ' "Rádió"
        .lblMetaData_00_Left(7).Caption = sysCaptions_common_metadata(73) ' "CLX kategória"
        
        .lblMetaData_00_Left(8).Caption = sysCaptions_common_metadata(79)  ' "Korhatár"
        .lblMetaData_00_Left(14).Caption = sysCaptions_common_metadata(80) ' "Mttv 83. §"
        .lblMetaData_00_Left(33).Caption = sysCaptions_common_metadata(82) ' "Saját gyártás."
        
        .lblMetaData_00_Left(23).Caption = sysCaptions_common_metadata(81) ' "Közszolgálat"
        .lblMetaData_00_Left(34).Caption = sysCaptions_common_metadata(83) ' "Mûsorszám típ."
        
        .optMttvCLX(0).Caption = sysCaptions_common_expression(11) ' Nem
        .optMttvCLX(1).Caption = sysCaptions_common_expression(10) ' Igen
        
        .optOwnProductionCLX(0).Caption = sysCaptions_common_expression(11) ' Nem
        .optOwnProductionCLX(1).Caption = sysCaptions_common_expression(10) ' Igen
        
        .lblMetaData_07_Left(20).Caption = sysCaptions_common_metadata(159) 'Beállítások
        
        .lblMetaData_00_Left(16).Caption = sysCaptions_common_metadata(160) ' "Kezdõ szignál"
        .lblMetaData_00_Left(17).Caption = sysCaptions_common_metadata(161) ' "Aláfestõ zene"
        .lblMetaData_00_Left(18).Caption = sysCaptions_common_metadata(162) ' "Aláfestõ kihalkítás"
        .lblMetaData_00_Left(19).Caption = sysCaptions_common_metadata(163) ' "Elválasztó szignál"
        .lblMetaData_00_Left(20).Caption = sysCaptions_common_metadata(164) ' "Lezáró szignál"
        
        '07_songs right
        .chkMetaData_07_SongIsVisible.Caption = sysCaptions_common_metadata(145) ' "Adásban látható"
        .chkMetaData_07_JingleIsActing.Caption = sysCaptions_common_metadata(146) ' "Automatikus szerkesztésben"
        .lblMetaData_07_Right(0).Caption = sysCaptions_common_metadata(147) ' "Napszak filter"
        
        .cmdSetAllToFilled.Caption = sysCaptions_common_metadata(150) ' "mind tilt"
        .cmdSetAllToEmpty.Caption = sysCaptions_common_metadata(151) ' "mind eng."
        
        '02_msm left
        .lblMetaData_02_Left(0).Caption = sysCaptions_common_metadata(170) ' "Közremûködõ"
        
        .lblMetaData_02_Left(1).Caption = sysCaptions_common_metadata(171) ' "Közremûködõ"
        .lblMetaData_02_Left(2).Caption = sysCaptions_common_metadata(172) ' "biográfiai "
        .lblMetaData_02_Left(3).Caption = sysCaptions_common_metadata(173) ' "adatai"
        
        .lblMetaData_02_Left(4).Caption = sysCaptions_common_metadata(174) ' "Közremûködõ"
        .lblMetaData_02_Left(5).Caption = sysCaptions_common_metadata(175) ' "szerepe"
        
        .lblMetaData_02_Left(7).Caption = sysCaptions_common_metadata(176) ' "Szerkesztõ"
        .lblMetaData_02_Left(8).Caption = sysCaptions_common_metadata(177) ' "Szerkesztõ 2"
        
        '02_msm right
        .lblMetaData_02_Right(0).Caption = sysCaptions_common_metadata(178) ' "Szereposztás"
        
        '03_production left
        .lblMetaData_03_Left(0).Caption = sysCaptions_common_metadata(180) ' "Felvétel"
        .lblMetaData_03_Left(1).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Left(2).Caption = sysCaptions_common_metadata(182) ' "Felvétel helye"
        .lblMetaData_03_Left(3).Caption = sysCaptions_common_metadata(183) ' "Felvétel módja"
        .lblMetaData_03_Left(4).Caption = sysCaptions_common_metadata(184) ' "Digitalizáló"
        .lblMetaData_03_Left(5).Caption = sysCaptions_common_metadata(185) ' "Módosítás"
        .lblMetaData_03_Left(6).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Left(7).Caption = sysCaptions_common_metadata(187) ' "Mód. helye"
        .lblMetaData_03_Left(8).Caption = sysCaptions_common_metadata(188) ' "Mód. módja"
        .lblMetaData_03_Left(9).Caption = sysCaptions_common_metadata(189) ' "Módosító"
        .lblMetaData_03_Left(10).Caption = sysCaptions_common_metadata(190) ' "Forrás"
        .lblMetaData_03_Left(11).Caption = sysCaptions_common_metadata(191) ' "Forráshordozó"
        .lblMetaData_03_Left(12).Caption = sysCaptions_common_metadata(192) ' "Minõség"
        .lblMetaData_03_Left(13).Caption = sysCaptions_common_metadata(193) ' "MFN azonosító"
        .lblMetaData_03_Left(14).Caption = sysCaptions_common_metadata(194) ' "Archív objektum"
        .lblMetaData_03_Left(15).Caption = sysCaptions_common_metadata(195) ' "rögzítõje"
        
        '03_production right
        .lblMetaData_03_Right(0).Caption = sysCaptions_common_metadata(196) ' "Adatfelvitel"
        .lblMetaData_03_Right(1).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Right(2).Caption = sysCaptions_common_metadata(197) ' "Adatf. helye"
        .lblMetaData_03_Right(3).Caption = sysCaptions_common_metadata(198) ' "Adatf. módja"
        .lblMetaData_03_Right(4).Caption = sysCaptions_common_metadata(199) ' "Adatok rögzítõje"
        .lblMetaData_03_Right(5).Caption = sysCaptions_common_metadata(200) ' "Adatok módosítása
        .lblMetaData_03_Right(6).Caption = sysCaptions_common_metadata(181) ' "Idõpont"
        .lblMetaData_03_Right(7).Caption = sysCaptions_common_metadata(187) ' "Mód. helye"
        .lblMetaData_03_Right(8).Caption = sysCaptions_common_metadata(188) ' "Mód. módja"
        .lblMetaData_03_Right(9).Caption = sysCaptions_common_metadata(189) ' "Módosító"
        .lblMetaData_03_Right(10).Caption = sysCaptions_common_metadata(201) '"Lektoráló"
        .lblMetaData_03_Right(11).Caption = sysCaptions_common_metadata(202) ' "Érvényesség"
        .lblMetaData_03_Right(12).Caption = sysCaptions_common_metadata(203) ' "dátuma"
        .lblMetaData_03_Right(13).Caption = sysCaptions_common_metadata(204) ' "Szerzõi jog"
        .lblMetaData_03_Right(14).Caption = sysCaptions_common_metadata(205) ' "lejárati dátuma"
        
        
        '04_ontheair left
        .lblMetaData_04_Left(0).Caption = sysCaptions_common_metadata(210) ' "Elsõ sugárzás dátuma"
        .lblMetaData_04_Left(1).Caption = sysCaptions_common_metadata(211) ' "Elsõ sugárzás idõpontja"
        .lblMetaData_04_Left(2).Caption = sysCaptions_common_metadata(212) ' "Elõször sugárzó adó"
        .lblMetaData_04_Left(3).Caption = sysCaptions_common_metadata(213) ' "Utolsó sugárzás"
        .lblMetaData_04_Left(4).Caption = sysCaptions_common_metadata(214) ' "Utolsó sugárzás idõpont."
        .lblMetaData_04_Left(5).Caption = sysCaptions_common_metadata(215) ' "Utolsó sugárzó adó"
        
        '04_ontheair right
        .lblMetaData_04_Right(0).Caption = sysCaptions_common_metadata(216) ' "További sugárzás dátuma"
        .lblMetaData_04_Right(1).Caption = sysCaptions_common_metadata(217) ' "További sugárzás idõpontja"
        .lblMetaData_04_Right(2).Caption = sysCaptions_common_metadata(218) ' "További sugárzó adó"
        
        '05_contact
        .lblMetaData_05_Left(0).Caption = sysCaptions_common_metadata(220) ' "Kapcsolat típusa"
        .lblMetaData_05_Left(1).Caption = sysCaptions_common_metadata(221) ' "Származási hely"
        .lblMetaData_05_Left(2).Caption = sysCaptions_common_metadata(222) ' "Származási idõ"
        .lblMetaData_05_Left(3).Caption = sysCaptions_common_metadata(223) ' "Jogok"
        .lblMetaData_05_Left(4).Caption = sysCaptions_common_metadata(224) ' "Jogosultság-belsõ"
        .lblMetaData_05_Left(5).Caption = sysCaptions_common_metadata(225) ' "Jogosultság-külsõ"
        
        '06_remark
        .lblMetaData_06_Left(0).Caption = sysCaptions_common_metadata(230) ' "Munkaszám"
        .lblMetaData_06_Left(1).Caption = sysCaptions_common_metadata(231) ' "Kiegészítõ"
        .lblMetaData_06_Left(2).Caption = sysCaptions_common_metadata(232) ' "információk"
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataCaptions_AtStart: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
Public Sub setMetaDataLayout_Preview()
On Error GoTo ErrorHandler

    

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_Preview: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub markMetaDataFlag(selectedFlag As String)
On Error GoTo ErrorHandler
    
    With frm42MetaData
        
        .btnFlagButton(0).backColor = &H404040
        .btnFlagButton(1).backColor = &H404040
        .btnFlagButton(2).backColor = &H404040
        .btnFlagButton(3).backColor = &H404040
        .btnFlagButton(4).backColor = &H404040
        
        .btnFlagButton(0).TextColor = &HFFFFFF
        .btnFlagButton(1).TextColor = &HFFFFFF
        .btnFlagButton(2).TextColor = &HFFFFFF
        .btnFlagButton(3).TextColor = &HFFFFFF
        .btnFlagButton(4).TextColor = &HFFFFFF
        
    
        Select Case selectedFlag
            Case "D"
                .btnFlagButton(0).backColor = &HFF&
            Case "S"
                .btnFlagButton(1).backColor = &HFFFF&
                .btnFlagButton(1).TextColor = vbBlack
            Case "C"
                .btnFlagButton(2).backColor = &HFFC0FF
            Case "V"
                .btnFlagButton(3).backColor = &HFF00&
                .btnFlagButton(3).TextColor = vbBlack
            Case "R"
                .btnFlagButton(4).backColor = &H80FF&
                .btnFlagButton(4).TextColor = vbBlack
            
        End Select
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "markMetaDataFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCueEditorVisibleLayout(toSetVisible As Boolean)
On Error GoTo ErrorHandler
    
    If App.LogMode = 0 Then Debug.Print "setCueEditorVisibleLayout: " & toSetVisible
    'Exit Sub
    
    With frm42MetaData
        .pctForm(9).Visible = toSetVisible
        .btnMenu(9).Enabled = True
        
        .VScroll1.Visible = toSetVisible
    
        If toSetVisible = True Then
            .pctForm(9).ZOrder 0
            .VScroll1.ZOrder 0
            
            setButton .btnMenu(9), True, .btnMenu(9).backColor
            '.btnMenu(9).backColor = &H80FF&
            
            setMetaDataLayout_Form
            resizeCueEditor .frmEmbedCueEditor
        Else
            '.btnMenu(9).backColor = &H808080
            setButton .btnMenu(9), False, .btnMenu(9).backColor
            setMetaDataLayout_AtStart
        End If
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCueEditorVisibleLayout: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Public Sub setMetaDataLayoutByFlag(selectedFlag As String)
On Error GoTo ErrorHandler
    
    Dim blnVisibleIfNotCLX As Boolean
    Dim blnAllLayout As Boolean
    Dim sngNonSongsOffset As Single
    
    With frm42MetaData
        Select Case selectedFlag
            Case "D"
                metaDataLogObjectID = -2
                blnVisibleIfNotSong = True
                blnVisibleIfNotCLX = True
                blnAllLayout = True
                sngNonSongsOffset = 0
                
                '120, 600, 1080, 1560, 2040, 2520, 3000, 3480, 3960, 4440, 4920
                
                .btnMenu(0).Visible = True: .btnMenu(0).top = 120
                .btnMenu(7).Visible = True: .btnMenu(7).top = 600:
                .btnMenu(1).Visible = True: .btnMenu(1).top = 1080
                .btnMenu(2).Visible = True: .btnMenu(2).top = 1560
                .btnMenu(3).Visible = True: .btnMenu(3).top = 2040
                .btnMenu(4).Visible = True: .btnMenu(4).top = 2520
                .btnMenu(5).Visible = True: .btnMenu(5).top = 3000
                .btnMenu(6).Visible = True: .btnMenu(6).top = 3480
                .btnMenu(8).Visible = True: .btnMenu(8).top = 3960
                .btnMenu(9).Visible = True: .btnMenu(9).top = 4440
                .btnMenu(10).Visible = True: .btnMenu(10).top = 4920
                
                If allowNewStuffs = True Then .btnMenu(11).Visible = True: .btnMenu(11).top = 5400
                
                
'                setButton .btnMenu(0), True, .btnMenu(0).backColor
'                setButton .btnMenu(1), True, .btnMenu(1).backColor
'                setButton .btnMenu(2), True, .btnMenu(2).backColor
'                setButton .btnMenu(3), True, .btnMenu(3).backColor
'                setButton .btnMenu(4), True, .btnMenu(4).backColor
'                setButton .btnMenu(5), True, .btnMenu(5).backColor
'                setButton .btnMenu(6), True, .btnMenu(6).backColor
'                setButton .btnMenu(7), True, .btnMenu(7).backColor
'                setButton .btnMenu(8), True, .btnMenu(8).backColor
'                setButton .btnMenu(9), True, .btnMenu(9).backColor
'                setButton .btnMenu(10), True, .btnMenu(10).backColor
'
                
                setButton .btnMenu(0), PERM_APP_12_mam_00_D, .btnMenu(0).backColor
                setButton .btnMenu(1), PERM_APP_12_mam_01_D, .btnMenu(1).backColor
                setButton .btnMenu(2), PERM_APP_12_mam_02_D, .btnMenu(2).backColor
                setButton .btnMenu(3), PERM_APP_12_mam_03_D, .btnMenu(3).backColor
                setButton .btnMenu(4), PERM_APP_12_mam_04_D, .btnMenu(4).backColor
                setButton .btnMenu(5), PERM_APP_12_mam_05_D, .btnMenu(5).backColor
                setButton .btnMenu(6), PERM_APP_12_mam_06_D, .btnMenu(6).backColor
                setButton .btnMenu(7), PERM_APP_12_mam_07_D, .btnMenu(7).backColor
                setButton .btnMenu(8), PERM_APP_12_mam_08_D, .btnMenu(8).backColor
                'setButton .btnMenu(9), PERM_APP_12_mam_09_D, .btnMenu(9).backColor
                setButton .btnMenu(10), PERM_APP_12_mam_10_D, .btnMenu(10).backColor
                
                
                'setButton .btnMenu(9), PERM_APP_12_mam_09_D, .btnMenu(9).backColor
                
                .lblMetaDataSoundType.Caption = "D"
                .lblMetaDataSoundType.backColor = &HFF&: .lblMetaDataSoundType.ForeColor = vbWhite
                .lblMetaDataType.Caption = " " & sysCaptions_common_metadata(26) '" dal"
                                
                .Caption = "Media Asset Management: " & sysCaptions_common_expression(30)
                .btnMenu(7).Caption = sysCaptions_common_metadata(32) '"Tulajdonságok"
                .btnMenu(7).ToolTipText = sysCaptions_common_metadata(42) ' "Dal tulajdonságai"
                
                
                .fraCategorySettings(0).Visible = True
                .fraCategorySettings(1).Visible = False ' jingles
                .fraCategorySettings(2).Visible = False 'clx
                '.fraCategorySettings(3).Visible = False 'voices
                
                .fraCuePoints.Visible = True
                .fraCuePoints.top = 3000
                .fraDayFilter.Visible = True
                .fraSoundFileOptions.Visible = True
                
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(71) '"Dal kategória"
                
                ' online picture
                .lblMetaData_01_Left(1).Visible = True
                .lblMetaData_01_Left(2).Visible = True: .lblMetaData_01_Left(2).Caption = sysCaptions_common_metadata(117) '
                .lblMetaData_01_Left(3).Visible = True
                
                .pctPicture(0).Visible = True
                .pctPicture(1).Visible = True
                .cmdPicture(0).Visible = True
                .cmdPicture(1).Visible = True
                
                .btnInSoundLabel(11).Visible = True ' category
                .btnVoiceNew.Caption = sysCaptions_common_metadata(50) '"Új dal"
                
                .chkMetaData_07_SongIsVisible.Visible = True
                

            Case "S"
                metaDataLogObjectID = -3
                blnVisibleIfNotSong = False
                blnVisibleIfNotCLX = True
                blnAllLayout = True
                sngNonSongsOffset = 3840 - 240 'album-performer1
                
                .btnMenu(0).Visible = True: .btnMenu(0).top = 120
                .btnMenu(7).Visible = True: .btnMenu(7).top = 600
                .btnMenu(1).Visible = True: .btnMenu(1).top = 1080
                .btnMenu(2).Visible = True: .btnMenu(2).top = 1560
                .btnMenu(3).Visible = True: .btnMenu(3).top = 2040
                .btnMenu(4).Visible = True: .btnMenu(4).top = 2520
                .btnMenu(5).Visible = True: .btnMenu(5).top = 3000
                .btnMenu(6).Visible = True: .btnMenu(6).top = 3480
                .btnMenu(8).Visible = True: .btnMenu(8).top = 3960
                .btnMenu(9).Visible = True: .btnMenu(10).top = 4440
                .btnMenu(10).Visible = True: .btnMenu(10).top = 4920
                If allowNewStuffs = True Then .btnMenu(11).Visible = True: .btnMenu(11).top = 5400
                 
                setButton .btnMenu(0), PERM_APP_12_mam_00_S, .btnMenu(0).backColor
                setButton .btnMenu(1), PERM_APP_12_mam_01_S, .btnMenu(1).backColor
                setButton .btnMenu(2), PERM_APP_12_mam_02_S, .btnMenu(2).backColor
                setButton .btnMenu(3), PERM_APP_12_mam_03_S, .btnMenu(3).backColor
                setButton .btnMenu(4), PERM_APP_12_mam_04_S, .btnMenu(4).backColor
                setButton .btnMenu(5), PERM_APP_12_mam_05_S, .btnMenu(5).backColor
                setButton .btnMenu(6), PERM_APP_12_mam_06_S, .btnMenu(6).backColor
                setButton .btnMenu(7), PERM_APP_12_mam_07_S, .btnMenu(7).backColor
                setButton .btnMenu(8), PERM_APP_12_mam_08_S, .btnMenu(8).backColor
                'setButton .btnMenu(9), PERM_APP_12_mam_09_S, .btnMenu(9).backColor
                setButton .btnMenu(10), PERM_APP_12_mam_10_S, .btnMenu(10).backColor
                
                
                .lblMetaDataSoundType.Caption = "S"
                .lblMetaDataSoundType.backColor = &HFFFF&: .lblMetaDataSoundType.ForeColor = vbBlack
                .lblMetaDataType.Caption = sysCaptions_common_metadata(27) & " " 'szignál"
                
                .Caption = "Media Asset Management: " & sysCaptions_common_expression(31)
                .btnMenu(7).Caption = sysCaptions_common_metadata(32) '"Tulajdonságok"
                .btnMenu(7).ToolTipText = sysCaptions_common_metadata(43) ' "Szignál tulajdonságai"
                
                '.fraFirstDay.top = 2160
                
                .fraCategorySettings(0).Visible = False ' songs
                .fraCategorySettings(1).Visible = True
                .fraCategorySettings(2).Visible = False 'clx
                '.fraCategorySettings(3).Visible = False 'voices
                
                .fraCuePoints.Visible = True
                .fraCuePoints.top = 1560
                .fraDayFilter.Visible = True
                .fraSoundFileOptions.Visible = True
                
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(72) ' "Szignál kategória"
                
                ' online picture
                .lblMetaData_01_Left(1).Visible = False
                .lblMetaData_01_Left(2).Visible = False
                .lblMetaData_01_Left(3).Visible = False
                
                .pctPicture(0).Visible = False
                .pctPicture(1).Visible = False
                .cmdPicture(0).Visible = False
                .cmdPicture(1).Visible = False
                
                .btnInSoundLabel(11).Visible = False ' category
                .btnVoiceNew.Caption = sysCaptions_common_metadata(51) '"Új szignál"
                
                .chkMetaData_07_SongIsVisible.Visible = False
                
                
            Case "C"
                metaDataLogObjectID = -4
                blnVisibleIfNotSong = False
                blnVisibleIfNotCLX = False
                blnAllLayout = True
                sngNonSongsOffset = 3840 - 240 'album-performer1
                
                .btnMenu(0).Visible = False:
                .btnMenu(7).Visible = True: .btnMenu(7).top = 120
                .btnMenu(1).Visible = False
                .btnMenu(2).Visible = False
                .btnMenu(3).Visible = False
                .btnMenu(4).Visible = False
                .btnMenu(5).Visible = False
                .btnMenu(6).Visible = False
                .btnMenu(8).Visible = True: .btnMenu(8).top = 600
                .btnMenu(9).Visible = False
                .btnMenu(10).Visible = True: .btnMenu(10).top = 1080
                .btnMenu(11).Visible = False
                
                setButton .btnMenu(7), PERM_APP_12_mam_07_C, .btnMenu(7).backColor
                setButton .btnMenu(8), PERM_APP_12_mam_08_C, .btnMenu(8).backColor
                
                .lblMetaDataSoundType.Caption = "C"
                .lblMetaDataSoundType.backColor = &HFFC0FF: .lblMetaDataSoundType.ForeColor = vbWhite
                .lblMetaDataType.Caption = sysCaptions_common_metadata(28) & " " 'clx"
                
                .Caption = "Media Asset Management: " & sysCaptions_common_expression(33)
                
                .btnMenu(7).Caption = sysCaptions_common_metadata(32) '"Tulajdonságok"
                .btnMenu(7).ToolTipText = sysCaptions_common_metadata(44) ' "Összetett mûsorelem tulajdonságai"
                
                '.fraFirstDay.top = 1680
                   
                .fraCategorySettings(0).Visible = False ' songs
                .fraCategorySettings(1).Visible = False ' jingles
                .fraCategorySettings(2).Visible = True
                '.fraCategorySettings(3).Visible = False 'voices
                
                .fraCuePoints.Visible = False
                .fraDayFilter.Visible = False
                .fraSoundFileOptions.Visible = False
                
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(73) ' "CLX kategória"
                
                .pctPicture(0).Visible = False
                .pctPicture(1).Visible = False
                .cmdPicture(0).Visible = False
                .cmdPicture(1).Visible = False
                
                .btnInSoundLabel(11).Visible = False ' category
                .btnVoiceNew.Caption = sysCaptions_common_metadata(52) '"Új CLX"
                
                .chkMetaData_07_SongIsVisible.Visible = False
                
            Case "V"
                metaDataLogObjectID = -5
                blnVisibleIfNotSong = False
                blnVisibleIfNotCLX = True
                blnAllLayout = True
                sngNonSongsOffset = 3840 - 240 'album-performer1
                
                .btnMenu(0).Visible = True: .btnMenu(0).top = 120
                .btnMenu(1).Visible = True: .btnMenu(1).top = 600
                .btnMenu(2).Visible = True: .btnMenu(2).top = 1080
                .btnMenu(3).Visible = True: .btnMenu(3).top = 1560
                .btnMenu(4).Visible = True: .btnMenu(4).top = 2040
                .btnMenu(5).Visible = True: .btnMenu(5).top = 2520
                .btnMenu(6).Visible = True: .btnMenu(6).top = 3000
                .btnMenu(8).Visible = True: .btnMenu(8).top = 3480
                .btnMenu(9).Visible = False
                .btnMenu(10).Visible = True: .btnMenu(10).top = 3960
                .btnMenu(11).Visible = False
                
                setButton .btnMenu(0), PERM_APP_12_mam_00_V, .btnMenu(0).backColor
                setButton .btnMenu(1), PERM_APP_12_mam_01_V, .btnMenu(1).backColor
                setButton .btnMenu(2), PERM_APP_12_mam_02_V, .btnMenu(2).backColor
                setButton .btnMenu(3), PERM_APP_12_mam_03_V, .btnMenu(3).backColor
                setButton .btnMenu(4), PERM_APP_12_mam_04_V, .btnMenu(4).backColor
                setButton .btnMenu(5), PERM_APP_12_mam_05_V, .btnMenu(5).backColor
                setButton .btnMenu(6), PERM_APP_12_mam_06_V, .btnMenu(6).backColor
                'setButton .btnMenu(7), PERM_APP_12_mam_07_V, .btnMenu(7).backColor
                setButton .btnMenu(8), PERM_APP_12_mam_08_V, .btnMenu(8).backColor
                setButton .btnMenu(10), PERM_APP_12_mam_10_V, .btnMenu(10).backColor
                
                .lblMetaDataSoundType.Caption = "V"
                .lblMetaDataSoundType.backColor = &HC000&: .lblMetaDataSoundType.ForeColor = vbWhite
                .lblMetaDataType.Caption = sysCaptions_common_metadata(29) & " " 'voice"
                
                .Caption = "Media Asset Management: " & sysCaptions_common_expression(34)
                 
                '.fraFirstDay.top = 1680
                
                .fraCategorySettings(0).Visible = False ' songs
                .fraCategorySettings(1).Visible = False ' jingles
                .fraCategorySettings(2).Visible = False 'clx
                
                .fraCuePoints.Visible = False
                .fraDayFilter.Visible = False
                .fraSoundFileOptions.Visible = True
                
                .lblMetaData_07_MainGroup.Caption = sysCaptions_common_metadata(74) '"Voice kategória"
                
                
                ' online picture
                .lblMetaData_01_Left(1).Visible = True
                .lblMetaData_01_Left(2).Visible = True: .lblMetaData_01_Left(2).Caption = ""
                .lblMetaData_01_Left(3).Visible = False
                
                .pctPicture(0).Visible = True
                .pctPicture(1).Visible = False
                .cmdPicture(0).Visible = True
                .cmdPicture(1).Visible = False
                
                .btnInSoundLabel(11).Visible = False ' category
                .btnVoiceNew.Caption = sysCaptions_common_metadata(53) '"Új voice"
                
                .chkMetaData_07_SongIsVisible.Visible = False
            
            Case "R"
                metaDataLogObjectID = -6
                blnVisibleIfNotSong = False
                blnVisibleIfNotCLX = True
                blnAllLayout = True
                sngNonSongsOffset = 3840 - 240 'album-performer1
                
                .btnMenu(0).Visible = True: .btnMenu(0).top = 120
                .btnMenu(1).Visible = True: .btnMenu(1).top = 600
                .btnMenu(2).Visible = True: .btnMenu(2).top = 1080
                .btnMenu(3).Visible = True: .btnMenu(3).top = 1560
                .btnMenu(4).Visible = True: .btnMenu(4).top = 2040
                .btnMenu(5).Visible = True: .btnMenu(5).top = 2520
                .btnMenu(6).Visible = True: .btnMenu(6).top = 3000
                .btnMenu(8).Visible = False
                .btnMenu(9).Visible = False
                .btnMenu(10).Visible = False
                .btnMenu(11).Visible = False
                
                setButton .btnMenu(0), PERM_APP_12_mam_00_R, .btnMenu(0).backColor
                setButton .btnMenu(1), PERM_APP_12_mam_01_R, .btnMenu(1).backColor
                setButton .btnMenu(2), PERM_APP_12_mam_02_R, .btnMenu(2).backColor
                setButton .btnMenu(3), PERM_APP_12_mam_03_R, .btnMenu(3).backColor
                setButton .btnMenu(4), PERM_APP_12_mam_04_R, .btnMenu(4).backColor
                setButton .btnMenu(5), PERM_APP_12_mam_05_R, .btnMenu(5).backColor
                setButton .btnMenu(6), PERM_APP_12_mam_06_R, .btnMenu(6).backColor
                
                
                .lblMetaDataSoundType.Caption = "R"
                .lblMetaDataSoundType.backColor = &H80FF&: .lblMetaDataSoundType.ForeColor = vbWhite
                .lblMetaDataType.Caption = sysCaptions_common_metadata(30) & " " 'voice"
                
                .Caption = "Media Asset Management: " & sysCaptions_common_expression(50)
                
                
                '.fraFirstDay.top = 1680
                
                .fraCategorySettings(0).Visible = False ' songs
                .fraCategorySettings(1).Visible = False ' jingles
                .fraCategorySettings(2).Visible = False 'clx
                
                .fraCuePoints.Visible = False
                .fraDayFilter.Visible = False
                .fraSoundFileOptions.Visible = True
                
                .lblMetaData_07_MainGroup.Caption = "" 'Reklám kategória"
                
                ' online picture
                .lblMetaData_01_Left(1).Visible = False
                .lblMetaData_01_Left(2).Visible = False
                .lblMetaData_01_Left(3).Visible = False
                
                .pctPicture(0).Visible = False
                .pctPicture(1).Visible = False
                .cmdPicture(0).Visible = False
                .cmdPicture(1).Visible = False
                
                .btnInSoundLabel(11).Visible = False ' category
                .btnVoiceNew.Caption = sysCaptions_common_metadata(54) '"Új reklám"
                
                .chkMetaData_07_SongIsVisible.Visible = True
        End Select
        
        
        If selectedFlag <> "C" Then
            
        Else
        
        End If
        
        ' radio and category
        If selectedFlag <> "R" Then
            .lblMetaData_00_Left(22).Visible = True
            .lblMetaData_07_MainGroup.Visible = True
            
            .cboMetaData_07_OwnerRadio.Visible = True
            .txtMetaData_07_MainGroup.Visible = True
        Else
            .lblMetaData_00_Left(22).Visible = False
            .lblMetaData_07_MainGroup.Visible = False
            
            .cboMetaData_07_OwnerRadio.Visible = False
            .txtMetaData_07_MainGroup.Visible = False
        End If
        
        
'        '00_basic
'        setMetaDataThisComponentLayout "titlealt", blnVisibleIfNotSong, 0, 0
'        setMetaDataThisComponentLayout "version", blnVisibleIfNotSong, 0, 0
'        setMetaDataThisComponentLayout "extid", blnVisibleIfNotSong, 0, 0
'
'
'
'        ' performers
'        setMetaDataThisComponentLayout "performer1", blnVisibleIfNotSong, 240, sngNonSongsOffset
'        setMetaDataThisComponentLayout "performer2", blnVisibleIfNotSong, 720, sngNonSongsOffset
'        setMetaDataThisComponentLayout "performer3", blnVisibleIfNotSong, 1200, sngNonSongsOffset
'
'        setMetaDataThisComponentLayout "collab0", blnVisibleIfNotSong, 720, sngNonSongsOffset
'        setMetaDataThisComponentLayout "collab1", blnVisibleIfNotSong, 1200, sngNonSongsOffset
'
'        setMetaDataThisComponentLayout "performerrole", blnVisibleIfNotSong, 1680, sngNonSongsOffset
'
'        setMetaDataThisComponentLayout "additionalperformers", blnVisibleIfNotSong, 2160, sngNonSongsOffset
'
'        If selectedFlag <> "D" Then
'            setMetaDataThisComponentLayout "language", blnAllLayout, 2880, 2640
'        Else
'            setMetaDataThisComponentLayout "language", blnAllLayout, 2880, sngNonSongsOffset
'        End If
'
'        setMetaDataThisComponentLayout "album", blnVisibleIfNotSong, 3840, sngNonSongsOffset
'
'        ' year
'        setMetaDataThisComponentLayout "year", blnVisibleIfNotCLX, 4320, sngNonSongsOffset
'        setMetaDataThisComponentLayout "publisher", blnVisibleIfNotCLX, 4800, sngNonSongsOffset
'        setMetaDataThisComponentLayout "author1", blnVisibleIfNotCLX, 5280, sngNonSongsOffset
'        setMetaDataThisComponentLayout "author2", blnVisibleIfNotCLX, 5760, sngNonSongsOffset
'        setMetaDataThisComponentLayout "author3", blnVisibleIfNotCLX, 6240, sngNonSongsOffset
'        setMetaDataThisComponentLayout "authorrole", blnVisibleIfNotCLX, 6720, sngNonSongsOffset
'
'        '07_songs
'        setMetaDataThisComponentLayoutSongsCategory "songs-category", blnVisibleIfNotSong, 2160, sngNonSongsOffset
        

    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayoutByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Private Sub setMetaDataThisComponentLayout(componentIS As String, toVisible As Boolean, topPosition As Single, minusOffset As Single)
On Error GoTo ErrorHandler
    
    Dim topPositionMinusOffset As Single
    
    topPositionMinusOffset = topPosition - minusOffset
    
    With frm42MetaData
        Select Case componentIS
            Case "titlealt"
                .lblMetaData_00_Left(2).Visible = toVisible
                .txtMetaData_00_Title(2).Visible = toVisible
            Case "version"
                .lblMetaData_00_Left(3).Visible = toVisible
                .txtMetaData_00_Title(4).Visible = toVisible
                
            Case "extid"
                If metaDataFlagIs = "D" Or metaDataFlagIs = "S" Then
                    .lblMetaData_00_Left(13).Visible = True
                    .txtMetaData_00_ExtID.Visible = True
                Else
                    .lblMetaData_00_Left(13).Visible = False
                    .txtMetaData_00_ExtID.Visible = False
                End If
            
            Case "performer1"
                .lblMetaData_00_Right(0).Visible = toVisible
                .txtMetaData_00_Performer(1).Visible = toVisible
                
                .lblMetaData_00_Right(0).top = topPositionMinusOffset
                .txtMetaData_00_Performer(1).top = topPositionMinusOffset
                .cboMetaData_00_Performer(1).top = topPositionMinusOffset
                .btnAddNewMetaData_00_Performer(1).top = topPositionMinusOffset

            Case "performer2"
                .lblMetaData_00_Right(1).Visible = toVisible
                .txtMetaData_00_Performer(2).Visible = toVisible
                
                .lblMetaData_00_Right(1).top = topPositionMinusOffset
                .txtMetaData_00_Performer(2).top = topPositionMinusOffset
                .cboMetaData_00_Performer(2).top = topPositionMinusOffset
                .btnAddNewMetaData_00_Performer(2).top = topPositionMinusOffset

            Case "performer3"
                .lblMetaData_00_Right(2).Visible = toVisible
                .txtMetaData_00_Performer(3).Visible = toVisible
                
                .lblMetaData_00_Right(2).top = topPositionMinusOffset
                .txtMetaData_00_Performer(3).top = topPositionMinusOffset
                .cboMetaData_00_Performer(3).top = topPositionMinusOffset
                .btnAddNewMetaData_00_Performer(3).top = topPositionMinusOffset
    
            Case "collab0"
                .cboCollab(0).Visible = toVisible
                .cboCollab(0).top = topPositionMinusOffset
            Case "collab1"
                .cboCollab(1).Visible = toVisible
                .cboCollab(1).top = topPositionMinusOffset
            
            Case "performerrole"
                .lblMetaData_00_Right(3).Visible = toVisible
                .cboMetaData_00_Role.Visible = toVisible
                
                .lblMetaData_00_Right(3).top = topPositionMinusOffset
                .cboMetaData_00_Role.top = topPositionMinusOffset
            
            Case "additionalperformers"
                .lblMetaData_00_Right(4).Visible = toVisible
                .txtMetaData_00_AdditionalPerformers.Visible = toVisible
                .lblMetaData_00_Right(5).Visible = toVisible
                
                .lblMetaData_00_Right(4).top = topPositionMinusOffset
                .txtMetaData_00_AdditionalPerformers.top = topPositionMinusOffset
                .btnAddNewMetaData_00_AdditionalPerformers.top = topPositionMinusOffset
                .lblMetaData_00_Right(5).top = topPositionMinusOffset + 240
                
            Case "language"
                .lblMetaData_00_Right(6).Visible = toVisible
                .txtMetaData_00_Language.Visible = toVisible
                
                .lblMetaData_00_Right(6).top = topPositionMinusOffset
                .txtMetaData_00_Language.top = topPositionMinusOffset
                .cboMetaData_00_Language.top = topPositionMinusOffset
                .btnAddNewMetaData_00_Language.top = topPositionMinusOffset
            
            Case "album"
                .lblMetaData_00_Right(7).Visible = toVisible
                .txtMetaData_00_Album.Visible = toVisible
                
                .lblMetaData_00_Right(7).top = topPositionMinusOffset
                .txtMetaData_00_Album.top = topPositionMinusOffset
                .cboMetaData_00_Album.top = topPositionMinusOffset
                .btnAddNewMetaData_00_Album.top = topPositionMinusOffset

            Case "year"
                .lblMetaData_00_Right(8).Visible = toVisible
                .txtMetaData_00_Year.Visible = toVisible
                
                .lblMetaData_00_Right(8).top = topPositionMinusOffset
                .txtMetaData_00_Year.top = topPositionMinusOffset

            Case "publisher"
                .lblMetaData_00_Right(9).Visible = toVisible
                .txtMetaData_00_Publisher.Visible = toVisible
                
                .lblMetaData_00_Right(9).top = topPositionMinusOffset
                .txtMetaData_00_Publisher.top = topPositionMinusOffset
                .cboMetaData_00_Publisher.top = topPositionMinusOffset
                .btnAddNewMetaData_00_Publisher.top = topPositionMinusOffset

            
            Case "author1"
                
                .lblMetaData_00_Right(10).Visible = toVisible
                .txtMetaData_00_Author(1).Visible = toVisible
                
                .lblMetaData_00_Right(10).top = topPositionMinusOffset
                .txtMetaData_00_Author(1).top = topPositionMinusOffset
                .cboMetaData_00_Author(1).top = topPositionMinusOffset
                .btnAddNewMetaData_00_Author(1).top = topPositionMinusOffset
            
            Case "author2"
                .lblMetaData_00_Right(11).Visible = toVisible
                .txtMetaData_00_Author(2).Visible = toVisible
                
                .lblMetaData_00_Right(11).top = topPositionMinusOffset
                .txtMetaData_00_Author(2).top = topPositionMinusOffset
                .cboMetaData_00_Author(2).top = topPositionMinusOffset
                .btnAddNewMetaData_00_Author(2).top = topPositionMinusOffset

            Case "author3"
                .lblMetaData_00_Right(12).Visible = toVisible
                .txtMetaData_00_Author(3).Visible = toVisible
                
                .lblMetaData_00_Right(12).top = topPositionMinusOffset
                .txtMetaData_00_Author(3).top = topPositionMinusOffset
                .cboMetaData_00_Author(3).top = topPositionMinusOffset
                .btnAddNewMetaData_00_Author(3).top = topPositionMinusOffset
            
            Case "authorrole"
                .lblMetaData_00_Right(13).Visible = toVisible
                .txtMetaData_00_AuthorRole.Visible = toVisible
                
                .lblMetaData_00_Right(13).top = topPositionMinusOffset
                .txtMetaData_00_AuthorRole.top = topPositionMinusOffset
            
          
            
        End Select
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataThisComponentLayout: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub setMetaDataThisComponentLayoutSongsCategory(componentIS As String, toVisible As Boolean, topPosition As Single, minusOffset As Single)
On Error GoTo ErrorHandler
    
    Dim topPositionMinusOffset As Single
     
    topPositionMinusOffset = topPosition - minusOffset
    
    With frm42MetaData
        Select Case componentIS
            '07_songs
            Case "songs-category"
                .chkMetaData_07_SongIsVisible.Visible = toVisible
                .chkMetaData_07_SongIsActing.Visible = toVisible
                
                .lblMetaData_07_Left(15).Visible = toVisible
                .lblMetaData_07_Left(10).Visible = toVisible
                .lblMetaData_07_Left(11).Visible = toVisible
                
                .txtMetaData_07_EndCue.Visible = toVisible
                .txtMetaData_07_LoopStart.Visible = toVisible
                .txtMetaData_07_LoopEnd.Visible = toVisible
                .txtMetaData_07_HookStart.Visible = toVisible
                .txtMetaData_07_HookEnd.Visible = toVisible
                
                If metaDataFlagIs = "D" Then
                    .chkMetaData_07_JingleIsActing.Visible = False
                    
                    ' cue points
                    .fraCuePoints.top = 3840
                    .fraCuePoints.Width = 6255
                    
                    .fraDayFilter.top = 720
                Else
                    .chkMetaData_07_SongIsActing.Visible = True
                    ' cue points
                    .fraCuePoints.top = 2200
                    .fraCuePoints.Width = 2500
                    
                    .fraDayFilter.top = 400
                End If

        End Select
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataThisComponentLayoutSongsCategory: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub enableOrDisableMetaDataControls(toEnable As Boolean)
On Error GoTo ErrorHandler
    
    Dim backColor As Long
    Dim toLock As Boolean
    Dim buttonColor As Long
    
    Dim toEnableIfNotSong As Boolean
    
    If toEnable = True Then
        backColor = vbWhite
        buttonColor = &HC000&
        toLock = False
    Else
        backColor = &HE0E0E0
        buttonColor = &HE0E0E0
        toLock = True
    End If
    
    If toEnable = True Then
        toEnableIfNotSong = blnVisibleIfNotSong
    Else
        toEnableIfNotSong = False
    End If
    
    With frm42MetaData
        ' 00_basic
        ' left
        .txtMetaData_00_Title(0).Locked = toLock: .txtMetaData_00_Title(0).backColor = backColor
        .txtMetaData_00_Title(1).Locked = toLock: .txtMetaData_00_Title(1).backColor = backColor
        .txtMetaData_00_Title(2).Locked = toLock: .txtMetaData_00_Title(2).backColor = backColor
        .txtMetaData_00_Title(3).Locked = toLock: .txtMetaData_00_Title(3).backColor = backColor
        .txtMetaData_00_Title(4).Locked = toLock: .txtMetaData_00_Title(4).backColor = backColor
        
        '.txtMetaData_00_TitleType.Locked = toLock: .txtMetaData_00_TitleType.backColor = backColor
        '.cboMetaData_00_TitleType.Visible = toEnable
        
        .optClassification(0).Enabled = toEnable
        .optClassification(1).Enabled = toEnable
        .optClassification(2).Enabled = toEnable
        
        
        
        .txtMetaData_00_ExtID.Locked = toLock: .txtMetaData_00_ExtID.backColor = backColor
        .txtMetaData_00_OpusNr.Locked = toLock: .txtMetaData_00_OpusNr.backColor = backColor
        
        .cboMetaData_07_OwnerRadio.Locked = toLock: .cboMetaData_07_OwnerRadio.backColor = backColor
        
        .txtMetaData_07_MainGroup.Locked = toLock: .txtMetaData_07_MainGroup.backColor = backColor
        .cboMetaData_07_MainGroup.Visible = toEnable: .cboMetaData_07_MainGroup.ZOrder 0
        
        
        .txtMetaData_00_Genre.Locked = toLock: .txtMetaData_00_Genre.backColor = backColor
        .cboMetaData_00_Genre.Visible = False ': .cboMetaData_00_Genre.ZOrder 0
        
        .txtMetaData_07_Style.Locked = toLock: .txtMetaData_07_Style.backColor = backColor
        .cboMetaData_07_Style.Visible = toEnable: .cboMetaData_07_Style.ZOrder 0
        
        '.btnAddNewMetaData_07_MainGroup.Visible = toEnableIfNotSong
        .btnAddNewMetaData_07_Style.Visible = toEnable
        
        .txtMetaData_00_Language.Locked = toLock: .txtMetaData_00_Language.backColor = backColor
        .cboMetaData_00_Language.Visible = toEnable
        
        .optOrigin(0).Enabled = toEnable
        .optOrigin(1).Enabled = toEnable
        
        .cbo_00_Ages.Locked = toLock: .cbo_00_Ages.backColor = backColor
        
        .optMttv(0).Enabled = toEnable
        .optMttv(1).Enabled = toEnable
        
        .cboMetaData_00_PublicService.Locked = toLock: .cboMetaData_00_PublicService.backColor = backColor
        
        .optOwnProduction(0).Enabled = toEnable
        .optOwnProduction(1).Enabled = toEnable
        
        .cbo_00_ProgramType.Locked = toLock: .cbo_00_ProgramType.backColor = backColor
        
        'Debug.Print "toEnableIfNotSong: " & toEnableIfNotSong
        
        ' right
        .txtMetaData_00_Performer(1).Locked = toLock: .txtMetaData_00_Performer(1).backColor = backColor
        .txtMetaData_00_Performer(2).Locked = toLock: .txtMetaData_00_Performer(2).backColor = backColor
        .txtMetaData_00_Performer(3).Locked = toLock: .txtMetaData_00_Performer(3).backColor = backColor
        
        
        If metaDataFlagIs = "C" Then
            .cboMetaData_00_Performer(1).Visible = toEnableIfNotSong 'False
            .cboMetaData_00_Performer(2).Visible = toEnableIfNotSong 'False
            .cboMetaData_00_Performer(3).Visible = toEnableIfNotSong 'False
        Else
            If toLock = False Then
                .cboMetaData_00_Performer(1).Visible = True
                .cboMetaData_00_Performer(2).Visible = True
                .cboMetaData_00_Performer(3).Visible = True
            Else
                .cboMetaData_00_Performer(1).Visible = False
                .cboMetaData_00_Performer(2).Visible = False
                .cboMetaData_00_Performer(3).Visible = False
            End If
        End If
        
        .cboCollab(0).Locked = toLock: .cboCollab(0).backColor = backColor
        .cboCollab(1).Locked = toLock: .cboCollab(1).backColor = backColor
        
        .cboMetaData_00_Role.Locked = toLock: .cboMetaData_00_Role.backColor = backColor
        
        .txtMetaData_00_AdditionalPerformers.Locked = toLock: .txtMetaData_00_AdditionalPerformers.backColor = backColor
        
        
        
        .txtMetaData_00_Album.Locked = toLock: .txtMetaData_00_Album.backColor = backColor
        .cboMetaData_00_Album.Visible = toEnableIfNotSong
        
        .txtMetaData_00_TrackNr.Locked = toLock: .txtMetaData_00_TrackNr.backColor = backColor
        
        .txtMetaData_00_Year.Locked = toLock: .txtMetaData_00_Year.backColor = backColor
        .txtMetaData_00_Month.Locked = toLock: .txtMetaData_00_Month.backColor = backColor
        
        
        .txtMetaData_00_Publisher.Locked = toLock: .txtMetaData_00_Publisher.backColor = backColor
        .cboMetaData_00_Publisher.Visible = toEnable

        
        .txtMetaData_00_Author(1).Locked = toLock: .txtMetaData_00_Author(1).backColor = backColor
        .cboMetaData_00_Author(1).Visible = toEnable
        
        .txtMetaData_00_Author(2).Locked = toLock: .txtMetaData_00_Author(2).backColor = backColor
        .cboMetaData_00_Author(2).Visible = toEnable
        
        .txtMetaData_00_Author(3).Locked = toLock: .txtMetaData_00_Author(3).backColor = backColor
        .cboMetaData_00_Author(3).Visible = toEnable
        
        .txtMetaData_00_AdditionalAuthors.Locked = toLock: .txtMetaData_00_AdditionalAuthors.backColor = backColor
        
        .txtMetaData_00_AuthorRole.Locked = toLock: .txtMetaData_00_AuthorRole.backColor = backColor
        
        
        .dtpMetaData_00_FirstDay.Enabled = toEnable
        .dtpMetaData_00_LastDay.Enabled = toEnable
        .dtpMetaData_00_DayOfDeletion.Enabled = toEnable
        
        ' 00 addnew
        '.btnAddNewMetaData_00_TitleType.Visible = toEnable
        .btnAddNewMetaData_00_Language.Visible = toEnable
        
        .btnAddNewMetaData_00_Performer(1).Visible = toEnable
        .btnAddNewMetaData_00_Performer(2).Visible = toEnable
        .btnAddNewMetaData_00_Performer(3).Visible = toEnable
        
        .btnAddNewMetaData_00_AdditionalPerformers.Visible = toEnable
        
        .btnAddNewMetaData_00_Album.Visible = toEnable
        .btnAddNewMetaData_00_Publisher.Visible = toEnable

        .btnAddNewMetaData_00_Author(1).Visible = toEnable
        .btnAddNewMetaData_00_Author(2).Visible = toEnable
        .btnAddNewMetaData_00_Author(3).Visible = toEnable

        
        ' 01_contents
        .rtfMetaData_01_Text.Locked = toLock: .rtfMetaData_01_Text.backColor = backColor
        .shaMetaData_01_Text.backColor = backColor
        
        .rtfMetaData_01_Description.Locked = toLock: .rtfMetaData_01_Description.backColor = backColor
        .shaMetaData_01_Description.backColor = backColor
        
        .txtMetaData_01_ShortInfo.Locked = toLock: .txtMetaData_01_ShortInfo.backColor = backColor
        
        .txtMetaData_01_Genre.Locked = toLock: .txtMetaData_01_Genre.backColor = backColor
        .cboMetaData_01_Genre.Visible = toEnable
        
        .txtMetaData_01_KeyWords.Locked = toLock: .txtMetaData_01_KeyWords.backColor = backColor
        
        ' 01 addnew
        .btnAddNewMetaData_01_Genre.Visible = toEnable
        
        
        ' 02_msm
        .txtMetaData_02_Contributor.Locked = toLock: .txtMetaData_02_Contributor.backColor = backColor
        .cboMetaData_02_Contributor.Visible = toEnable
        
        .rtfMetaData_02_ContributorData.Locked = toLock: .rtfMetaData_02_ContributorData.backColor = backColor
        .shaMetaData_02_ContributorData.backColor = backColor
        
        .txtMetaData_02_ContributorRole.Locked = toLock: .txtMetaData_02_ContributorRole.backColor = backColor
        '.shaMetaData_02_ContributorRole.backColor = backColor
        
        .rtfMetaData_02_Cast.Locked = toLock: .rtfMetaData_02_Cast.backColor = backColor
        .shaMetaData_02_Cast.backColor = backColor
        
        ' 02 addnew
        .btnAddNewMetaData_02_Contributor.Visible = toEnable
        
        .txtMetaData_00_Editor(1).Locked = toLock: .txtMetaData_00_Editor(1).backColor = backColor
        .cboMetaData_00_Editor(1).Visible = toEnable
        
        .txtMetaData_00_Editor(2).Locked = toLock: .txtMetaData_00_Editor(2).backColor = backColor
        .cboMetaData_00_Editor(2).Visible = toEnable
        
        
        ' 03_production
        .txtMetaData_03_Source.Locked = toLock: .txtMetaData_03_Source.backColor = backColor
        .cboMetaData_03_Source.Visible = toEnable
        
        .txtMetaData_03_SourceHolder.Locked = toLock: .txtMetaData_03_SourceHolder.backColor = backColor
        .cboMetaData_03_SourceHolder.Visible = toEnable
        
        .txtMetaData_03_MFNID.Locked = toLock: .txtMetaData_03_MFNID.backColor = backColor
        .cboMetaData_03_Quality.Visible = toEnable
        
        .txtMetaData_03_ArchiveRecorder.Locked = toLock: .txtMetaData_03_ArchiveRecorder.backColor = backColor
        .cboMetaData_03_ArchiveRecorder.Visible = toEnable
        
        .txtMetaData_03_Reviewer.Locked = toLock: .txtMetaData_03_Reviewer.backColor = backColor
        .cboMetaData_03_Reviewer.Visible = toEnable
        
        ' 03 addnew
        .btnAddNewMetaData_03_Source.Visible = toEnable
        .btnAddNewMetaData_03_SourceHolder.Visible = toEnable
        .btnAddNewMetaData_03_Quality.Visible = toEnable
        
        
        '04_ontheair
        .dtpMetaData_04_OnAirFirstDate.Enabled = toEnable
        .txtMetaData_04_OnAirFirstTime.Enabled = toEnable: .txtMetaData_04_OnAirFirstTime.backColor = backColor
        .txtMetaData_04_OnAirFirstRadio.Locked = toLock: .txtMetaData_04_OnAirFirstRadio.backColor = backColor
        .cboMetaData_04_OnAirFirstRadio.Visible = toEnable
        
        .dtpMetaData_04_OnAirLastDate.Enabled = toEnable
        .txtMetaData_04_OnAirLastTime.Enabled = toEnable: .txtMetaData_04_OnAirLastTime.backColor = backColor
        .txtMetaData_04_OnAirLastRadio.Locked = toLock: .txtMetaData_04_OnAirLastRadio.backColor = backColor
        .cboMetaData_04_OnAirLastRadio.Visible = toEnable
        
        .dtpMetaData_04_OnAirFurtherDate.Enabled = toEnable
        .txtMetaData_04_OnAirFurtherTime.Enabled = toEnable: .txtMetaData_04_OnAirFurtherTime.backColor = backColor
        .txtMetaData_04_OnAirFurtherRadio.Locked = toLock: .txtMetaData_04_OnAirFurtherRadio.backColor = backColor
        .cboMetaData_04_OnAirFurtherRadio.Visible = toEnable
        
        '05_contact
        .txtMetaData_05_ContactType.Locked = toLock: .txtMetaData_05_ContactType.backColor = backColor
        .cboMetaData_05_ContactType.Visible = toEnable
        
        .txtMetaData_05_OriginPlace.Locked = toLock: .txtMetaData_05_OriginPlace.backColor = backColor
        .cboMetaData_05_OriginPlace.Visible = toEnable
        
        .txtMetaData_05_OriginTime.Locked = toLock: .txtMetaData_05_OriginTime.backColor = backColor
        .cboMetaData_05_OriginTime.Visible = toEnable
        
        .txtMetaData_05_Rights.Locked = toLock: .txtMetaData_05_Rights.backColor = backColor
        .cboMetaData_05_Rights.Visible = toEnable
        
        .txtMetaData_05_PermissionInternal.Locked = toLock: .txtMetaData_05_PermissionInternal.backColor = backColor
        .cboMetaData_05_PermissionInternal.Visible = toEnable
        
        .txtMetaData_05_PermissionExternal.Locked = toLock: .txtMetaData_05_PermissionExternal.backColor = backColor
        .cboMetaData_05_PermissionExternal.Visible = toEnable
        
        .btnAddNewMetaData_05_ContactType.Visible = toEnable
        .btnAddNewMetaData_05_OriginPlace.Visible = toEnable
        .btnAddNewMetaData_05_OriginTime.Visible = toEnable
        .btnAddNewMetaData_05_Rights.Visible = toEnable
        .btnAddNewMetaData_05_PermissionInternal.Visible = toEnable
        .btnAddNewMetaData_05_PermissionExternal.Visible = toEnable
        
        '06_remark
        .txtMetaData_06_JobNumber.Locked = toLock: .txtMetaData_06_JobNumber.backColor = backColor
        .rtfMetaData_06_AdditionalInformation.Locked = toLock: .rtfMetaData_06_AdditionalInformation.backColor = backColor
        .shaMetaData_06_AdditionalInformation.backColor = backColor
        
        '07_songs
        
        
        
        .cboMetaData_07_HighCat.Locked = toLock: .cboMetaData_07_HighCat.backColor = backColor
        
        .cboMetaData_07_Fit.Locked = toLock: .cboMetaData_07_Fit.backColor = backColor
        
        
        
        .txtMetaData_07_Tempo.Locked = toLock: .txtMetaData_07_Tempo.backColor = backColor
        .cboMetaData_07_Tempo.Visible = toEnable
        
        .cboMetaData_07_StartingMode.Locked = toLock: .cboMetaData_07_StartingMode.backColor = backColor
        .cboMetaData_07_EndingMode.Locked = toLock: .cboMetaData_07_EndingMode.backColor = backColor
        
        .txtMetaData_07_StartTempo.Locked = toLock: .txtMetaData_07_StartTempo.backColor = backColor
        .txtMetaData_07_EndTempo.Locked = toLock: .txtMetaData_07_EndTempo.backColor = backColor
        
        .txtMetaData_07_Bpm.Locked = toLock: .txtMetaData_07_Bpm.backColor = backColor
                
        .chkMetaData_07_SongIsVisible.Enabled = toEnable
        .chkMetaData_07_SongIsActing.Enabled = toEnable
        
        .chkMetaData_07_JingleIsActing.Enabled = toEnable
        
        .cmdSetAllToEmpty.Visible = toEnableIfNotSong
        .cmdSetAllToFilled.Visible = toEnableIfNotSong
        
        
        
        .btnAddNewMetaData_07_Tempo.Visible = toEnableIfNotSong
        
        .txtMetaData_07_CLX_Title.Locked = toLock: .txtMetaData_07_CLX_Title.backColor = backColor
        .txtMetaData_07_CLX_ReferenceLength.Enabled = toEnable: .txtMetaData_07_CLX_ReferenceLength.backColor = backColor
        
        .cboMetaData_07_OwnerRadio_CLX.Locked = toLock: .cboMetaData_07_OwnerRadio_CLX.backColor = backColor
        
        .txtMetaData_07_MainGroup_CLX.Locked = toLock: .txtMetaData_07_MainGroup_CLX.backColor = backColor
        .cboMetaData_07_MainGroup_CLX.Visible = toEnable: .cboMetaData_07_MainGroup_CLX.ZOrder 0
        
        
        .cbo_00_Ages_CLX.Locked = toLock: .cbo_00_Ages_CLX.backColor = backColor
        
        .optMttvCLX(0).Enabled = toEnable
        .optMttvCLX(1).Enabled = toEnable
        
        .cboMetaData_00_PublicService_CLX.Locked = toLock: .cboMetaData_00_PublicService_CLX.backColor = backColor
        
        
        .optOwnProductionCLX(0).Enabled = toEnable
        .optOwnProductionCLX(1).Enabled = toEnable
        
        .cboMetaData_00_ProgramType_CLX.Locked = toLock: .cboMetaData_00_ProgramType_CLX.backColor = backColor
        
        
        .updCLXUnderVol.Enabled = toEnable
        
        
        If .txtMetaData_07_CLX(0).Tag > 0 Then
            .btnMetaData_07_CLXListen(0).Enabled = True
            .btnMetaData_07_CLXDelete(0).Enabled = True
        Else
            .btnMetaData_07_CLXListen(0).Enabled = False
            .btnMetaData_07_CLXDelete(0).Enabled = False
        End If
        
        If .txtMetaData_07_CLX(1).Tag > 0 Then
            .btnMetaData_07_CLXListen(1).Enabled = True
            .btnMetaData_07_CLXDelete(1).Enabled = True
        Else
            .btnMetaData_07_CLXListen(1).Enabled = False
            .btnMetaData_07_CLXDelete(1).Enabled = False
        End If
        
        If .txtMetaData_07_CLX(3).Tag > 0 Then
            .btnMetaData_07_CLXListen(3).Enabled = True
            .btnMetaData_07_CLXDelete(3).Enabled = True
        Else
            .btnMetaData_07_CLXListen(3).Enabled = False
            .btnMetaData_07_CLXDelete(3).Enabled = False
        End If
        
        If .txtMetaData_07_CLX(4).Tag > 0 Then
            .btnMetaData_07_CLXListen(4).Enabled = True
            .btnMetaData_07_CLXDelete(4).Enabled = True
        Else
            .btnMetaData_07_CLXListen(4).Enabled = False
            .btnMetaData_07_CLXDelete(4).Enabled = False
        End If
        
        
        If toEnable = False Then
            .txtMetaData_07_CLX(0).backColor = backColor
            .txtMetaData_07_CLX(1).backColor = backColor
            .txtMetaData_07_CLX(2).backColor = backColor
            .txtMetaData_07_CLX(3).backColor = backColor
            .txtMetaData_07_CLX(4).backColor = backColor
        Else
            .txtMetaData_07_CLX(0).backColor = &HFF00&
            .txtMetaData_07_CLX(1).backColor = &HFF00&
            .txtMetaData_07_CLX(2).backColor = &HFF00&
            .txtMetaData_07_CLX(3).backColor = &HFF00&
            .txtMetaData_07_CLX(4).backColor = &HFF00&
        End If
        
        'If App.LogMode = 0 Then Debug.Print "enableOrDisableMetaDataControls: " & toEnable
        
        If toEnable = True Then
            If metaDataFlagIs = "D" Or metaDataFlagIs = "S" Then
                If sFileExist(.txtMetaData_00_Path.text) = True Then
                    setButton .btnMenu(9), True, .btnMenu(9).backColor
                    '.btnMenu(9).Visible = True
                Else
                    '.btnMenu(9).Enabled = True
                    setButton .btnMenu(9), False, .btnMenu(9).backColor
                    '.btnMenu(9).Visible = False
                End If
            End If
        Else
            .btnMenu(9).Enabled = True
            setCueEditorVisibleLayout False
            setButton .btnMenu(9), False, .btnMenu(9).backColor
            '.btnMenu(9).Visible = False
        End If
        
        
        
        ' hide addnew components
        .txtAddNewMetaData_00.Visible = False
        .txtAddNewMetaData_01.Visible = False
        .txtAddNewMetaData_02.Visible = False
        .txtAddNewMetaData_03.Visible = False
        .txtAddNewMetaData_05.Visible = False
        .txtAddNewMetaData_07.Visible = False
                
        .btnAddNewMetaData_00_OKCancel(0).Visible = False
        .btnAddNewMetaData_00_OKCancel(1).Visible = False
         
        .btnAddNewMetaData_01_OKCancel(0).Visible = False
        .btnAddNewMetaData_01_OKCancel(1).Visible = False
        
        .btnAddNewMetaData_02_OKCancel(0).Visible = False
        .btnAddNewMetaData_02_OKCancel(1).Visible = False
        
        .btnAddNewMetaData_03_OKCancel(0).Visible = False
        .btnAddNewMetaData_03_OKCancel(1).Visible = False
        
        .btnAddNewMetaData_05_OKCancel(0).Visible = False
        .btnAddNewMetaData_05_OKCancel(1).Visible = False
        
        .btnAddNewMetaData_07_OKCancel(0).Visible = False
        .btnAddNewMetaData_07_OKCancel(1).Visible = False
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableOrDisableMetaDataControls: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataControlValues(direction As String)
On Error GoTo ErrorHandler
    
    With frm42MetaData
        Select Case direction
            Case "clear"
                
                ' header
                 .lblMetaDataTitle.Caption = ""
                 .lblMetaDataID.Tag = 0
                 .lblMetaDataID.Caption = ""
                 
                 .lblMetaDataType.Tag = ""
                 .lblMetaDataType.Caption = ""
                 
                 .lblMetaDataCreatedUpdated(0).Caption = ""
                 .lblMetaDataCreatedUpdated(1).Caption = ""
                 
                 ' 00_basic
                 ' left
                .txtMetaData_00_Title(0).text = ""
                .txtMetaData_00_Title(1).text = ""
                .txtMetaData_00_Title(2).text = ""
                .txtMetaData_00_Title(3).text = ""
                .txtMetaData_00_Title(4).text = ""
                
                '.txtMetaData_00_TitleType.text = ""
                '.cboMetaData_00_TitleType.text = ""
                
                .optClassification(0).value = False
                .optClassification(1).value = False
                .optClassification(2).value = False
                
                .txtMetaData_00_ExtID.text = ""
                .txtMetaData_00_OpusNr.text = ""
                
                .cboMetaData_07_OwnerRadio.text = ""
                
                .txtMetaData_07_MainGroup.text = ""
                .cboMetaData_07_MainGroup.text = ""
                
                .txtMetaData_00_Genre.text = ""
                .cboMetaData_00_Genre.text = ""
                
                .txtMetaData_07_Style.text = ""
                .cboMetaData_07_Style.text = ""
                
                .txtMetaData_00_Language.text = ""
                .cboMetaData_00_Language.text = ""
                
                .optOrigin(0).value = False
                .optOrigin(1).value = False
                
                .cbo_00_Ages.text = ""
                
                .optMttv(0).value = False
                .optMttv(1).value = False
                
                .cboMetaData_00_PublicService.text = ""
                
                .optOwnProduction(0).value = False
                .optOwnProduction(1).value = False
                
                .cbo_00_ProgramType.text = ""
                
                .txtMetaData_00_Length.text = ""
                .txtMetaData_00_Format.text = ""
                .txtMetaData_00_Path.text = ""
                .txtMetaData_00_FileLength.text = ""
                .btnListenSound.Visible = False
                .btnExportSound.Visible = False
                
                
                
                ' right
                .txtMetaData_00_Performer(1).text = ""
                .cboMetaData_00_Performer(1).text = ""
                
                .txtMetaData_00_Performer(2).text = ""
                .cboMetaData_00_Performer(2).text = ""
                
                .txtMetaData_00_Performer(3).text = ""
                .cboMetaData_00_Performer(3).text = ""
                
                .cboCollab(0).text = ""
                .cboCollab(1).text = ""
                
                .txtMetaData_00_AdditionalPerformers.text = ""
                
                .cboMetaData_00_Role.text = ""
                
                .txtMetaData_00_Album.text = ""
                .cboMetaData_00_Album.text = ""
                
                .txtMetaData_00_TrackNr.text = ""
                
                .txtMetaData_00_Year.text = 0
                .txtMetaData_00_Month.text = 0
                
                
                
                .txtMetaData_00_Publisher.text = ""
                .cboMetaData_00_Publisher.text = ""

                
                .txtMetaData_00_Author(1).text = ""
                .cboMetaData_00_Author(1).text = ""
                
                .txtMetaData_00_Author(2).text = ""
                .cboMetaData_00_Author(2).text = ""
                
                .txtMetaData_00_Author(3).text = ""
                .cboMetaData_00_Author(3).text = ""
                
                .txtMetaData_00_AdditionalAuthors.text = ""
                
                .txtMetaData_00_AuthorRole.text = ""
                
                .asxMetaData_00_FirstDay.Caption = ""
                .asxMetaData_00_LastDay.Caption = ""
                .asxMetaData_00_DayOfDeletion.Caption = ""
                
                .lblMetaData_00_Status.backColor = &HE0E0E0
                
                ' 01_contents
                .rtfMetaData_01_Text.text = ""
                .txtMetaData_01_ShortInfo.text = ""
                
                .txtMetaData_01_Genre.text = ""
                .cboMetaData_01_Genre.text = ""
                
                .txtMetaData_01_KeyWords.text = ""
                
                .rtfMetaData_01_Description.text = ""

                Set .pctPicture(0).Picture = LoadPicture()
                Set .pctPicture(1).Picture = LoadPicture()

                
                ' 02_msm
                .txtMetaData_02_Contributor.text = ""
                .cboMetaData_02_Contributor.text = ""
                
                .rtfMetaData_02_ContributorData.text = ""
                
                .txtMetaData_02_ContributorRole.text = ""
                
                .rtfMetaData_02_Cast.text = ""
                
                .txtMetaData_00_Editor(1).text = ""
                .cboMetaData_00_Editor(1).text = ""
                
                .txtMetaData_00_Editor(2).text = ""
                .cboMetaData_00_Editor(2).text = ""
                
                ' 03_production
                .asxMetaData_03_RecordDate.Caption = ""
                .txtMetaData_03_RecordComputer.text = ""
                .txtMetaData_03_RecordMode.text = ""
                .txtMetaData_03_RecorderUser.text = ""
                
                .asxMetaData_03_RecordModifyDate.Caption = ""
                .txtMetaData_03_RecordModifyComputer.text = ""
                .txtMetaData_03_RecordModifyMode.text = ""
                .txtMetaData_03_RecordModifyUser.text = ""
                
                .asxMetaData_03_DataCreationDate.Caption = ""
                .txtMetaData_03_DataCreationComputer.text = ""
                .txtMetaData_03_DataCreationMode.text = ""
                .txtMetaData_03_DataCreationUser.text = ""
                
                .asxMetaData_03_DataModifyDate.Caption = ""
                .txtMetaData_03_DataModifyComputer.text = ""
                .txtMetaData_03_DataModifyMode.text = ""
                .txtMetaData_03_DataModifyUser.text = ""
                
                
                .txtMetaData_03_Source.text = ""
                .cboMetaData_03_Source.text = ""
                
                .txtMetaData_03_SourceHolder.text = ""
                .cboMetaData_03_SourceHolder.text = ""
                
                .txtMetaData_03_MFNID.text = ""
                
                .txtMetaData_03_Quality.text = ""
                .cboMetaData_03_Quality.text = ""
                
                .txtMetaData_03_ArchiveRecorder.text = ""
                .cboMetaData_03_ArchiveRecorder.text = ""
                
                ' 03 right
                .txtMetaData_03_Reviewer.text = ""
                .cboMetaData_03_Reviewer.text = ""
                
                .asxMetaData_03_ValidityDate.Caption = ""
                .asxMetaData_03_CopyrightExpirationDate.Caption = ""
                
                
                '04_ontheair
                .asxMetaData_04_OnAirFirstDate.Caption = ""
                .txtMetaData_04_OnAirFirstTime.text = ""
                .cboMetaData_04_OnAirFirstRadio.text = ""
                
                .asxMetaData_04_OnAirLastDate.Caption = ""
                .txtMetaData_04_OnAirLastTime.text = ""
                .cboMetaData_04_OnAirLastRadio.text = ""
                
                .asxMetaData_04_OnAirFurtherDate.Caption = ""
                .txtMetaData_04_OnAirFurtherTime.text = ""
                .cboMetaData_04_OnAirFurtherRadio.text = ""
                
                '05_contact
                .txtMetaData_05_ContactType.text = ""
                .cboMetaData_05_ContactType.text = ""
                
                .txtMetaData_05_OriginPlace.text = ""
                .cboMetaData_05_OriginPlace.text = ""
                
                .txtMetaData_05_OriginTime.text = ""
                .cboMetaData_05_OriginTime.text = ""
                
                .txtMetaData_05_Rights.text = ""
                .cboMetaData_05_Rights.text = ""
                
                .txtMetaData_05_PermissionInternal.text = ""
                .cboMetaData_05_PermissionInternal.text = ""
                
                .txtMetaData_05_PermissionExternal.text = ""
                .cboMetaData_05_PermissionExternal.text = ""
                
                '06_remark
                .txtMetaData_06_JobNumber.text = ""
                .rtfMetaData_06_AdditionalInformation.text = ""
                
                '07_songs
                
                
                .txtMetaData_07_CLX_Title.text = ""
                .txtMetaData_07_CLX_ReferenceLength.text = "00:00"
                
                
                .cboMetaData_07_OwnerRadio_CLX.text = ""
                
                
                .txtMetaData_07_MainGroup_CLX.text = ""
                .cboMetaData_07_MainGroup_CLX.text = ""
                
                .cbo_00_Ages_CLX.text = ""
                
                
                .optMttvCLX(0).value = False
                .optMttvCLX(1).value = False
                
                .cboMetaData_00_PublicService_CLX.text = ""
                
                .optOwnProductionCLX(0).value = False
                .optOwnProductionCLX(1).value = False
                
                .cboMetaData_00_ProgramType_CLX.text = ""
                
                .updCLXUnderVol.value = 0
                
                .txtMetaData_07_CLX(0).text = ""
                .txtMetaData_07_CLX(1).text = ""
                .txtMetaData_07_CLX(3).text = ""
                .txtMetaData_07_CLX(4).text = ""
                
                .txtMetaData_07_CLX(0).Tag = 0
                .txtMetaData_07_CLX(1).Tag = 0
                .txtMetaData_07_CLX(3).Tag = 0
                .txtMetaData_07_CLX(4).Tag = 0
                
                .btnMetaData_07_CLXListen(0).Enabled = False
                .btnMetaData_07_CLXListen(1).Enabled = False
                .btnMetaData_07_CLXListen(3).Enabled = False
                .btnMetaData_07_CLXListen(4).Enabled = False
                
                .btnMetaData_07_CLXDelete(0).Enabled = False
                .btnMetaData_07_CLXDelete(1).Enabled = False
                .btnMetaData_07_CLXDelete(3).Enabled = False
                .btnMetaData_07_CLXDelete(4).Enabled = False
       
                
                .cboMetaData_07_HighCat.text = ""
                
                .cboMetaData_07_Fit.text = ""
                
                
                
                .txtMetaData_07_Tempo.text = ""
                .cboMetaData_07_Tempo.text = ""
                
                .cboMetaData_07_StartingMode.text = ""
                .cboMetaData_07_EndingMode.text = ""
                
                .txtMetaData_07_StartTempo.text = ""
                .txtMetaData_07_EndTempo.text = ""
                
                .txtMetaData_07_Bpm.text = ""
                
                .txtMetaData_07_StartCue.text = ""
                .txtMetaData_07_StartCue.Tag = 0
                
                .txtMetaData_07_Intro1.text = ""
                .txtMetaData_07_Intro1.Tag = 0
                
                .txtMetaData_07_NextCue.text = ""
                .txtMetaData_07_NextCue.Tag = 0
                
                .txtMetaData_07_FadeCue.text = ""
                .txtMetaData_07_FadeCue.Tag = 0
                
                .txtMetaData_07_LoopStart.text = ""
                .txtMetaData_07_LoopStart.Tag = 0
                
                .txtMetaData_07_LoopEnd.text = ""
                .txtMetaData_07_LoopEnd.Tag = 0
                
                .txtMetaData_07_HookStart.text = ""
                .txtMetaData_07_HookStart.Tag = 0
                
                .txtMetaData_07_HookEnd.text = ""
                .txtMetaData_07_HookEnd.Tag = 0
                
                .txtMetaData_07_EndCue.text = ""
                .txtMetaData_07_EndCue.Tag = 0
                
                .txtMetaData_07_TotalLength.text = ""
                .txtMetaData_07_TotalLength.Tag = 0
                
                .txtMetaData_07_Volume.text = ""
                .txtMetaData_07_Volume.Tag = 0
                
                .chkMetaData_07_SongIsVisible.value = 0
                .chkMetaData_07_SongIsActing.value = 0
                
                initDayFilterGrid "setMetaDataControlValues: clear"
                showSoundFilterCommand ""
                
                
                Case "edit"
                    '.cboNewsFeedRadio.text = Trim(.lblNewsFeedRadio.Caption)
                    '.cboNewsFeedGroup.text = Trim(.lblNewsFeedGroup.Caption)
                    '.cboNewsFeedCategory.text = Trim(.lblNewsFeedCategory.Caption)
                    '.cboNewsFeedSubCategory.text = Trim(.lblNewsFeedSubCategory.Caption)
                
                Case "show"
                    '.lblNewsFeedRadio.Caption = " " & .cboNewsFeedRadio.text
                    '.lblNewsFeedGroup.Caption = " " & .cboNewsFeedGroup.text
                    '.lblNewsFeedCategory.Caption = " " & .cboNewsFeedCategory.text
                    '.lblNewsFeedSubCategory.Caption = " " & .cboNewsFeedSubCategory.text
        End Select
    End With
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataControlValues: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataControlDefaultValuesByFlag()
On Error GoTo ErrorHandler
        
    With frm42MetaData
        .chkMetaData_07_SongIsVisible.value = 1
        .chkMetaData_07_SongIsActing.value = 1
        .chkMetaData_07_JingleIsActing.value = 1
        
        .optClassification(0).value = True
        .optMttv(0).value = True
        .optMttvCLX(0).value = True
        
        SelectItemDataInDBCombo .cbo_00_Ages, 1
        SelectItemDataInDBCombo .cbo_00_Ages_CLX, 1
        
        .txtMetaData_00_Year.text = Year(Now)
        .txtMetaData_00_Month.text = Month(Now)
        
        Select Case metaDataFlagIs
            Case "D"
                .optOrigin(0).value = True
                .optOwnProduction(0).value = True
            Case "S"
                .optOrigin(1).value = True
                .optOwnProduction(1).value = True
            Case "V", "R"
                .optOrigin(1).value = True
                .optOwnProduction(1).value = True
            
            Case "C"
                .optOwnProductionCLX(1).value = True
                
        End Select
        
        Select Case metaDataFlagIs
            Case "D", "S", "C", "R"
                
            
                .dtpMetaData_00_FirstDay.value = FormatDateTime(Date, vbShortDate)
                .dtpMetaData_00_LastDay.value = FormatDateTime(UnixToNormal(1893448800), vbShortDate) '"2030.01.01"
                .dtpMetaData_00_DayOfDeletion.value = FormatDateTime(UnixToNormal(1893448800), vbShortDate) '"2030.01.01"
                
                .dtpMetaData_03_ValidityDate.value = FormatDateTime(UnixToNormal(1893448800), vbShortDate) '"2030.01.01"
                .dtpMetaData_03_CopyrightExpirationDate.value = FormatDateTime(UnixToNormal(1893448800), vbShortDate) '"2030.01.01"
                
            Case "V"
                .dtpMetaData_00_FirstDay.value = FormatDateTime(Date, vbShortDate)
                .dtpMetaData_00_LastDay.value = FormatDateTime(Date + 14, vbShortDate)
                .dtpMetaData_00_DayOfDeletion.value = FormatDateTime(Date + 21, vbShortDate)
                
                .dtpMetaData_03_ValidityDate.value = FormatDateTime(Date + 21, vbShortDate)
                .dtpMetaData_03_CopyrightExpirationDate.value = FormatDateTime(Date + 21, vbShortDate)
                
        End Select
        
        .dtpMetaData_04_OnAirFirstDate.value = .dtpMetaData_00_FirstDay.value
        .dtpMetaData_04_OnAirLastDate.value = .dtpMetaData_00_LastDay.value
        .dtpMetaData_04_OnAirFurtherDate.value = .dtpMetaData_00_LastDay.value
        
        .txtMetaData_04_OnAirFirstTime.text = "00:00:00"
        .txtMetaData_04_OnAirLastTime.text = "23:59:59"
        .txtMetaData_04_OnAirFurtherTime.text = "23:59:59"
        
        If metaDataRadioOwnerIsMain > 0 Then
            SelectItemDataInDBCombo .cboMetaData_04_OnAirFirstRadio, metaDataRadioOwnerIsMain
            SelectItemDataInDBCombo .cboMetaData_04_OnAirLastRadio, metaDataRadioOwnerIsMain
            SelectItemDataInDBCombo .cboMetaData_04_OnAirFurtherRadio, metaDataRadioOwnerIsMain
        Else
            SelectItemDataInDBCombo .cboMetaData_04_OnAirFirstRadio, 1
            SelectItemDataInDBCombo .cboMetaData_04_OnAirLastRadio, 1
            SelectItemDataInDBCombo .cboMetaData_04_OnAirFurtherRadio, 1
        End If
        
        ' display dates
        .asxMetaData_00_FirstDay.Caption = FormatDateTime(.dtpMetaData_00_FirstDay.value, vbShortDate) & " " & GetDay(.dtpMetaData_00_FirstDay.value)
        .asxMetaData_00_LastDay.Caption = FormatDateTime(.dtpMetaData_00_LastDay.value, vbShortDate) & " " & GetDay(.dtpMetaData_00_LastDay.value)
        .asxMetaData_00_DayOfDeletion.Caption = FormatDateTime(.dtpMetaData_00_DayOfDeletion.value, vbShortDate) & " " & GetDay(.dtpMetaData_00_DayOfDeletion.value)
        
        .asxMetaData_04_OnAirFirstDate.Caption = FormatDateTime(.dtpMetaData_04_OnAirFirstDate.value, vbShortDate) & " " & GetDay(.dtpMetaData_04_OnAirFirstDate.value)
        .asxMetaData_04_OnAirLastDate.Caption = FormatDateTime(.dtpMetaData_04_OnAirLastDate.value, vbShortDate) & " " & GetDay(.dtpMetaData_04_OnAirLastDate.value)
        .asxMetaData_04_OnAirFurtherDate.Caption = FormatDateTime(.dtpMetaData_04_OnAirFurtherDate.value, vbShortDate) & " " & GetDay(.dtpMetaData_04_OnAirFurtherDate.value)
        
        
        .asxMetaData_03_ValidityDate.Caption = FormatDateTime(.dtpMetaData_03_ValidityDate, vbShortDate) & " " & GetDay(.dtpMetaData_03_ValidityDate.value)
        .asxMetaData_03_CopyrightExpirationDate.Caption = FormatDateTime(.dtpMetaData_03_CopyrightExpirationDate, vbShortDate) & " " & GetDay(.dtpMetaData_03_CopyrightExpirationDate.value)
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataControlDefaultValuesByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataLayout_Form()
10    On Error GoTo ErrorHandler
          
          Dim formWidth As Single
          Dim formHeight As Single
          Dim formHalf As Single
          Dim labelWidth As Single
          Dim rightComponentsLeft_Label As Single
          Dim rightComponentsLeft_TextBox As Single
          Dim componentsWidth_Max As Single
          Dim componentsWidth_Max_Rtf As Single
          Dim componentsWidth_Max_DataCombo As Single
          Dim componentsWidth_Max_AddNew As Single
          Dim leftButtonsLeft As Single
          Dim leftButtonsLeftModified1 As Single
          Dim leftButtonsLeftModified1_OK As Single
          Dim leftButtonsLeftModified2 As Single
          Dim leftButtonsLeftModified2_OK As Single
          Dim rightButtonsLeft As Single
          Dim leftButtonsLeft_OK As Single
          Dim rightButtonsLeft_OK As Single
          
20        With frm42MetaData
30            .asxButtons.top = .pctMenu.Height - .asxButtons.Height
40            formWidth = .Width - .pctMenu.Width
50            formHeight = .Height - (.pctTop.Height + defCaptionHeight)
60            formHalf = (formWidth / 2) - 140
70            labelWidth = 1815
80            rightComponentsLeft_Label = formHalf + 100
90            rightComponentsLeft_TextBox = rightComponentsLeft_Label + labelWidth + 100
100           componentsWidth_Max = formHalf - (.txtMetaData_00_Title(0).Left + 100)
110           componentsWidth_Max_Rtf = componentsWidth_Max - 200
120           componentsWidth_Max_DataCombo = componentsWidth_Max - 360
130           componentsWidth_Max_AddNew = componentsWidth_Max_DataCombo - 360
140           leftButtonsLeft = .txtMetaData_00_Title(0).Left + (componentsWidth_Max - 360)
150           rightButtonsLeft = rightComponentsLeft_TextBox + (componentsWidth_Max - 360)
160           leftButtonsLeft_OK = leftButtonsLeft - 360
170           rightButtonsLeft_OK = rightButtonsLeft - 360
              
180           leftButtonsLeftModified1 = leftButtonsLeft + 120
190           leftButtonsLeftModified1_OK = leftButtonsLeftModified1 - 360
200           leftButtonsLeftModified2 = leftButtonsLeft + 350
210           leftButtonsLeftModified2_OK = leftButtonsLeftModified2 - 360
              
              
              ' header
220           .lblMetaDataTitle.Width = componentsWidth_Max + 1000
230           .lblMetaDataCreatedUpdated(0).Width = .lblMetaDataTitle.Width - 800
240           .lblMetaDataCreatedUpdated(1).Width = .lblMetaDataTitle.Width - 800
               
250           .lblMetaDataHeader_Label(4).Left = rightComponentsLeft_Label + .pctMenu.Width
260           .lblMetaDataHeader_Label(5).Left = .lblMetaDataHeader_Label(4).Left
              
270           .lblMetaDataCreatedUpdated(0).Left = .lblMetaDataHeader_Label(4).Left + .lblMetaDataHeader_Label(4).Width + 80
280           .lblMetaDataCreatedUpdated(1).Left = .lblMetaDataCreatedUpdated(0).Left
              
290           .lblMetaData_00_Status.Left = (.lblMetaDataTitle.Left + .lblMetaDataTitle.Width) - .lblMetaData_00_Status.Width
300           .lblMetaDataHeader_Label(3).Left = .lblMetaData_00_Status.Left - (.lblMetaDataHeader_Label(3).Width + 40)
310           .lblMetaDataType.Left = .lblMetaDataHeader_Label(3).Left - (.lblMetaDataType.Width + 100)
320           .lblMetaDataHeader_Label(2).Left = .lblMetaDataType.Left - (.lblMetaDataHeader_Label(2).Width + 40)
              
              ' 00_basic
330           If .pctForm(0).Visible = True Then Call setMetaDataLayout_00(0, formWidth, formHeight, formHalf, _
                                        componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, _
                                        rightComponentsLeft_Label, rightComponentsLeft_TextBox, _
                                        leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, _
                                        leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)
              
              ' 01_contents
340           If .pctForm(1).Visible = True Then Call setMetaDataLayout_01(1, formWidth, formHeight, formHalf, _
                                        componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, _
                                        rightComponentsLeft_Label, rightComponentsLeft_TextBox, _
                                        leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, _
                                        leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)
              
              ' 02_msm
350           If .pctForm(2).Visible = True Then Call setMetaDataLayout_02(2, formWidth, formHeight, formHalf, _
                                        componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, _
                                        rightComponentsLeft_Label, rightComponentsLeft_TextBox, _
                                        leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, _
                                        leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)
       
              ' 03_production
360           If .pctForm(3).Visible = True Then Call setMetaDataLayout_03(3, formWidth, formHeight, formHalf, _
                                        componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, _
                                        rightComponentsLeft_Label, rightComponentsLeft_TextBox, _
                                        leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, _
                                        leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)
              
              ' 04_ontheair
370           If .pctForm(4).Visible = True Then
380               .pctForm(4).Width = formWidth
390               .pctForm(4).Height = formHeight
400           End If
               
              ' 05_contact
410           If .pctForm(5).Visible = True Then Call setMetaDataLayout_05(5, formWidth, formHeight, formHalf, _
                                        componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, _
                                        rightComponentsLeft_Label, rightComponentsLeft_TextBox, _
                                        leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, _
                                        leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)
              
              ' 06_remark
420           If .pctForm(6).Visible = True Then
430               .pctForm(6).Width = formWidth
440               .pctForm(6).Height = formHeight
450           End If
              
              ' 07_songs
460           If .pctForm(7).Visible = True Then Call setMetaDataLayout_07(7, formWidth, formHeight, formHalf, _
                                        componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, _
                                        rightComponentsLeft_Label, rightComponentsLeft_TextBox, _
                                        leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, _
                                        leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)

              
              ' 08_grouping
470           With .pctForm(8)
480               If .Visible = True Then
490                   .Width = formWidth
500                   .Height = formHeight
510               End If
520           End With
              
              
              ' 09_cue editor
530           With .pctForm(9)
540               If .Visible = True Then
550                   .Width = formWidth
560                   .Height = (formHeight / 2)
570                   .top = frm42MetaData.Height - (.Height + 400)
580               End If
590           End With
              
              ' categorization
600           With .pctForm(11)
610               If .Visible = True Then
620                   .Width = formWidth
630                   .Height = formHeight
650               End If
660           End With
              
670           With .VScroll1
680               .Left = frm42MetaData.Width - (.Width + 120)
690               .top = frm42MetaData.pctTop.Height
700               .Height = formHeight - frm42MetaData.pctForm(9).Height
710           End With
              
720       End With
          
ExitFromSub:
730       Exit Sub
ErrorHandler:
740       Call ErrorLogWrite("ERR", "setMetaDataLayout_Form: " & Err.Number & "  " & Err.Description & " " & Erl)
750       Resume ExitFromSub
End Sub

Private Sub setMetaDataLayout_00(ByVal Index As Integer, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, _
                                 ByVal componentsWidth_Max As Single, _
                                 ByVal componentsWidth_Max_Rtf As Single, _
                                 ByVal componentsWidth_Max_DataCombo As Single, _
                                 ByVal componentsWidth_Max_AddNew As Single, _
                                 ByVal rightComponentsLeft_Label As Single, _
                                 ByVal rightComponentsLeft_TextBox As Single, _
                                 ByVal leftButtonsLeft As Single, _
                                 ByVal rightButtonsLeft As Single, _
                                 ByVal leftButtonsLeft_OK As Single, _
                                 ByVal rightButtonsLeft_OK As Single, _
                                 ByVal leftButtonsLeftModified1 As Single, _
                                 ByVal leftButtonsLeftModified1_OK As Single, _
                                 ByVal leftButtonsLeftModified2 As Single, _
                                 ByVal leftButtonsLeftModified2_OK As Single)
On Error GoTo ErrorHandler

    Dim i As Integer
    
    With frm42MetaData
        ' 00_basic left side
        .pctForm(Index).Width = formWidth
        .pctForm(Index).Height = formHeight
        
        .txtMetaData_00_Title(0).Width = componentsWidth_Max
        .txtMetaData_00_Title(1).Width = componentsWidth_Max
        .txtMetaData_00_Title(2).Width = componentsWidth_Max
        .txtMetaData_00_Title(3).Width = componentsWidth_Max
        .txtMetaData_00_Title(4).Width = componentsWidth_Max
        
        .fraMetaDataOptionButtons(0).Width = componentsWidth_Max
        
        '.txtMetaData_00_TitleType.Width = componentsWidth_Max
        '.cboMetaData_00_TitleType.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_OpusNr.Width = (.txtMetaData_00_Title(0).Left + .txtMetaData_00_Title(0).Width) - .txtMetaData_00_OpusNr.Left
        
        .cboMetaData_07_OwnerRadio.Width = componentsWidth_Max
        .txtMetaData_07_MainGroup.Width = componentsWidth_Max
        .cboMetaData_07_MainGroup.Width = componentsWidth_Max
        
        .cboMetaData_00_Genre.Width = componentsWidth_Max
        .txtMetaData_00_Genre.Width = componentsWidth_Max
        
        .cboMetaData_07_Style.Width = componentsWidth_Max_DataCombo
        .txtMetaData_07_Style.Width = componentsWidth_Max
        
        .btnAddNewMetaData_07_Style.Left = (.cboMetaData_07_Style.Left + .cboMetaData_07_Style.Width) + 10
        .btnAddNewMetaData_07_Style.ZOrder 0
        
        .cboMetaData_00_Language.Width = componentsWidth_Max_DataCombo
        .txtMetaData_00_Language.Width = componentsWidth_Max
        
        .btnAddNewMetaData_00_Language.Left = (.cboMetaData_00_Language.Left + .cboMetaData_00_Language.Width) + 10
        .btnAddNewMetaData_00_Language.ZOrder 0
        
        .cbo_00_Ages.Width = (.txtMetaData_00_Title(0).Left + .txtMetaData_00_Title(0).Width) - .cbo_00_Ages.Left
        .cboMetaData_00_PublicService.Width = .cbo_00_Ages.Width
        .cbo_00_ProgramType.Width = .cbo_00_Ages.Width
        
        '.fraSoundFileOptions.Width = .txtMetaData_00_Title(4).Left + (.txtMetaData_00_Title(4).Width - 100)
                  
   
        
        
        
        ' right
        .txtMetaData_00_Performer(1).Width = componentsWidth_Max
        .cboMetaData_00_Performer(1).Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_Performer(2).Width = componentsWidth_Max - (.cboCollab(0).Width + 40)
        .cboMetaData_00_Performer(2).Width = componentsWidth_Max_DataCombo - (.cboCollab(0).Width + 40)
        
        .txtMetaData_00_Performer(3).Width = .txtMetaData_00_Performer(2).Width
        .cboMetaData_00_Performer(3).Width = .cboMetaData_00_Performer(2).Width
        
        .txtMetaData_00_AdditionalPerformers.Width = componentsWidth_Max_DataCombo
        
        

        
        .txtMetaData_00_Album.Width = componentsWidth_Max
        .cboMetaData_00_Album.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_Publisher.Width = componentsWidth_Max
        .cboMetaData_00_Publisher.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_Author(1).Width = componentsWidth_Max
        .cboMetaData_00_Author(1).Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_Author(2).Width = componentsWidth_Max
        .cboMetaData_00_Author(2).Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_Author(3).Width = componentsWidth_Max
        .cboMetaData_00_Author(3).Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_AdditionalAuthors.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_00_AuthorRole.Width = componentsWidth_Max
        
        ' right left
        For i = .lblMetaData_00_Right.LBound To .lblMetaData_00_Right.UBound
            .lblMetaData_00_Right(i).Left = rightComponentsLeft_Label
        Next i
        
        .txtMetaData_00_Performer(1).Left = rightComponentsLeft_TextBox
        .cboMetaData_00_Performer(1).Left = rightComponentsLeft_TextBox
        .cboCollab(0).Left = rightComponentsLeft_TextBox
        .cboCollab(1).Left = rightComponentsLeft_TextBox
        .txtMetaData_00_Performer(2).Left = .cboCollab(0).Left + .cboCollab(0).Width + 40
        .txtMetaData_00_Performer(3).Left = .txtMetaData_00_Performer(2).Left
        .cboMetaData_00_Performer(2).Left = .txtMetaData_00_Performer(2).Left
        .cboMetaData_00_Performer(3).Left = .txtMetaData_00_Performer(2).Left
        
        .cboMetaData_00_Role.Left = rightComponentsLeft_TextBox
        .txtMetaData_00_AdditionalPerformers.Left = rightComponentsLeft_TextBox
        
      
        
        .txtMetaData_00_Album.Left = rightComponentsLeft_TextBox
        .cboMetaData_00_Album.Left = rightComponentsLeft_TextBox
        
        ' track nr
        .txtMetaData_00_TrackNr.Left = rightComponentsLeft_TextBox
        .lblMetaData_00_Middle(0).Left = .txtMetaData_00_TrackNr.Left + .txtMetaData_00_TrackNr.Width + 80
        
        ' year, month
        .txtMetaData_00_Year.Left = .lblMetaData_00_Middle(0).Left + .lblMetaData_00_Middle(0).Width + 80
        .txtMetaData_00_Month.Left = .txtMetaData_00_Year.Left + .txtMetaData_00_Year.Width + 80
        
        
        .txtMetaData_00_Publisher.Left = rightComponentsLeft_TextBox
        .cboMetaData_00_Publisher.Left = rightComponentsLeft_TextBox

        
        .txtMetaData_00_Author(1).Left = rightComponentsLeft_TextBox
        .cboMetaData_00_Author(1).Left = rightComponentsLeft_TextBox
        
        .txtMetaData_00_Author(2).Left = rightComponentsLeft_TextBox
        .cboMetaData_00_Author(2).Left = rightComponentsLeft_TextBox
        
        .txtMetaData_00_Author(3).Left = rightComponentsLeft_TextBox
        .cboMetaData_00_Author(3).Left = rightComponentsLeft_TextBox
        
        .txtMetaData_00_AdditionalAuthors.Left = rightComponentsLeft_TextBox
        
        .txtMetaData_00_AuthorRole.Left = rightComponentsLeft_TextBox
        
        
       
        
        .txtMetaData_00_Format.Width = componentsWidth_Max
        
        .txtMetaData_00_Path.Width = componentsWidth_Max - 1100
        .btnListenSound.Left = .txtMetaData_00_Path.Left + .txtMetaData_00_Path.Width + 80
        .btnExportSound.Left = .btnListenSound.Left + .btnListenSound.Width + 80
        
        .txtMetaData_00_FileLength.Width = componentsWidth_Max - 3120
        
        
        .asxMetaData_00_FirstDay.Left = rightComponentsLeft_TextBox
        .asxMetaData_00_LastDay.Left = rightComponentsLeft_TextBox
        .asxMetaData_00_DayOfDeletion.Left = rightComponentsLeft_TextBox
        
        .dtpMetaData_00_FirstDay.Left = (.asxMetaData_00_FirstDay.Left + .asxMetaData_00_FirstDay.Width) + 10
        .dtpMetaData_00_LastDay.Left = .dtpMetaData_00_FirstDay.Left
        .dtpMetaData_00_DayOfDeletion.Left = .dtpMetaData_00_FirstDay.Left
        
        ' addnew
        '.btnAddNewMetaData_00_TitleType.Left = leftButtonsLeft
        
        
        .btnAddNewMetaData_00_Performer(1).Left = rightButtonsLeft
        .btnAddNewMetaData_00_Performer(2).Left = rightButtonsLeft
        .btnAddNewMetaData_00_Performer(3).Left = rightButtonsLeft
        
        .btnAddNewMetaData_00_AdditionalPerformers.Left = rightButtonsLeft
        
           
        .btnAddNewMetaData_00_Album.Left = rightButtonsLeft
        .btnAddNewMetaData_00_Publisher.Left = rightButtonsLeft
        
        .btnAddNewMetaData_00_Author(1).Left = rightButtonsLeft
        .btnAddNewMetaData_00_Author(2).Left = rightButtonsLeft
        .btnAddNewMetaData_00_Author(3).Left = rightButtonsLeft
        
        Select Case .txtAddNewMetaData_00.Tag
            Case "07_Style", "00_Language"
                .btnAddNewMetaData_00_OKCancel(0).Left = leftButtonsLeft_OK
                .btnAddNewMetaData_00_OKCancel(1).Left = leftButtonsLeft
'                .txtAddNewMetaData_00.Width = componentsWidth_Max_AddNew
            
            Case Else
                .btnAddNewMetaData_00_OKCancel(0).Left = rightButtonsLeft_OK
                .btnAddNewMetaData_00_OKCancel(1).Left = rightButtonsLeft
                
                Select Case .txtAddNewMetaData_00.Tag
                    Case "00_Performer2", "00_Performer3"
                        .txtAddNewMetaData_00.Width = componentsWidth_Max_AddNew - (.cboCollab(0).Width + 40)
                    Case Else
                        .txtAddNewMetaData_00.Width = componentsWidth_Max_AddNew
                End Select
        End Select
        
        
        '.asxMetaData_00_FirstDay.Left = rightComponentsLeft_TextBox
        '.asxMetaData_00_LastDay.Left = rightComponentsLeft_TextBox
        
        
        '.dtpMetaData_00_FirstDay.Left = rightComponentsLeft_TextBox + .asxMetaData_00_FirstDay.Width + 10
        '.dtpMetaData_00_LastDay.Left = .dtpMetaData_00_FirstDay.Left
        
        
        '.lblMetaData_00_DayOfDeletion.Left = .dtpMetaData_00_FirstDay.Left + .dtpMetaData_00_FirstDay.Width + 40
        '.asxMetaData_00_DayOfDeletion.Left = .lblMetaData_00_DayOfDeletion.Left
        '.dtpMetaData_00_DayOfDeletion.Left = .asxMetaData_00_DayOfDeletion.Left + .asxMetaData_00_DayOfDeletion.Width + 10
        
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_00: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub setMetaDataLayout_01(ByVal Index As Integer, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, _
                                 ByVal componentsWidth_Max As Single, _
                                 ByVal componentsWidth_Max_Rtf As Single, _
                                 ByVal componentsWidth_Max_DataCombo As Single, _
                                 ByVal componentsWidth_Max_AddNew As Single, _
                                 ByVal rightComponentsLeft_Label As Single, _
                                 ByVal rightComponentsLeft_TextBox As Single, _
                                 ByVal leftButtonsLeft As Single, _
                                 ByVal rightButtonsLeft As Single, _
                                 ByVal leftButtonsLeft_OK As Single, _
                                 ByVal rightButtonsLeft_OK As Single, _
                                 ByVal leftButtonsLeftModified1 As Single, _
                                 ByVal leftButtonsLeftModified1_OK As Single, _
                                 ByVal leftButtonsLeftModified2 As Single, _
                                 ByVal leftButtonsLeftModified2_OK As Single)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    With frm42MetaData
        
        ' 01_contents left
        .pctForm(Index).Width = formWidth
        .pctForm(Index).Height = formHeight
        
        .shaMetaData_01_Text.Width = componentsWidth_Max
        .rtfMetaData_01_Text.Width = componentsWidth_Max_Rtf
        
        If metaDataFlagIs <> "D" And metaDataFlagIs <> "V" Then
            .shaMetaData_01_Text.Height = .Height - 3400
            .rtfMetaData_01_Text.Height = .shaMetaData_01_Text.Height - 200
        Else
            .shaMetaData_01_Text.Height = .Height - (3400 + 1000)
            .rtfMetaData_01_Text.Height = .shaMetaData_01_Text.Height - (200 + 1000)
            
            .lblMetaData_01_Left(1).top = .shaMetaData_01_Text.top + .shaMetaData_01_Text.Height + 200
            .lblMetaData_01_Left(2).top = .lblMetaData_01_Left(1).top
            .lblMetaData_01_Left(3).top = .lblMetaData_01_Left(1).top
            
            .pctPicture(0).top = .lblMetaData_01_Left(2).top + .lblMetaData_01_Left(2).Height + 20
            .pctPicture(1).top = .pctPicture(0).top
            
            .cmdPicture(0).top = .pctPicture(0).top + .pctPicture(0).Height - .cmdPicture(0).Height
            .cmdPicture(1).top = .cmdPicture(0).top
        End If
        
        
        ' 01_contents right
        ' left
        For i = .lblMetaData_01_Right.LBound To .lblMetaData_01_Right.UBound
            .lblMetaData_01_Right(i).Left = rightComponentsLeft_Label
        Next i
        
        
        .txtMetaData_01_Genre.Left = rightComponentsLeft_TextBox
        .cboMetaData_01_Genre.Left = rightComponentsLeft_TextBox
        
        .txtMetaData_01_KeyWords.Left = rightComponentsLeft_TextBox
        
        .txtMetaData_01_ShortInfo.Left = rightComponentsLeft_TextBox
        
        .shaMetaData_01_Description.Left = rightComponentsLeft_TextBox
        .rtfMetaData_01_Description.Left = rightComponentsLeft_TextBox + 100
        
        
        
        
        ' width
        .txtMetaData_01_Genre.Width = componentsWidth_Max
        .cboMetaData_01_Genre.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_01_KeyWords.Width = componentsWidth_Max
        
        .txtMetaData_01_ShortInfo.Width = componentsWidth_Max
        
        .shaMetaData_01_Description.Width = componentsWidth_Max
        .rtfMetaData_01_Description.Width = componentsWidth_Max_Rtf
        .shaMetaData_01_Description.Height = .shaMetaData_01_Text.Height - 1940
        .rtfMetaData_01_Description.Height = .shaMetaData_01_Description.Height - 200
        
        
        
        
     
        ' addnew
        .btnAddNewMetaData_01_Genre.Left = rightButtonsLeft
         
        ' common
        .btnAddNewMetaData_01_OKCancel(0).Left = leftButtonsLeft_OK
        .btnAddNewMetaData_01_OKCancel(1).Left = leftButtonsLeft
        .txtAddNewMetaData_01.Width = componentsWidth_Max_AddNew
        
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_01: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub setMetaDataLayout_02(ByVal Index As Integer, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, _
                                ByVal componentsWidth_Max As Single, _
                                 ByVal componentsWidth_Max_Rtf As Single, _
                                 ByVal componentsWidth_Max_DataCombo As Single, _
                                 ByVal componentsWidth_Max_AddNew As Single, _
                                 ByVal rightComponentsLeft_Label As Single, _
                                 ByVal rightComponentsLeft_TextBox As Single, _
                                 ByVal leftButtonsLeft As Single, _
                                 ByVal rightButtonsLeft As Single, _
                                 ByVal leftButtonsLeft_OK As Single, _
                                 ByVal rightButtonsLeft_OK As Single, _
                                 ByVal leftButtonsLeftModified1 As Single, _
                                 ByVal leftButtonsLeftModified1_OK As Single, _
                                 ByVal leftButtonsLeftModified2 As Single, _
                                 ByVal leftButtonsLeftModified2_OK As Single)
On Error GoTo ErrorHandler

    With frm42MetaData
        ' 02_msm left
        .pctForm(Index).Width = formWidth
        .pctForm(Index).Height = formHeight
        
        .txtMetaData_02_Contributor.Width = componentsWidth_Max
        .cboMetaData_02_Contributor.Width = componentsWidth_Max_DataCombo
        
        .shaMetaData_02_ContributorData.Width = componentsWidth_Max
        .rtfMetaData_02_ContributorData.Width = componentsWidth_Max_Rtf
        .txtMetaData_02_ContributorRole.Width = componentsWidth_Max
        
        ' 02_msm right
        ' left
        .lblMetaData_02_Right(0).Left = rightComponentsLeft_Label
        .shaMetaData_02_Cast.Left = rightComponentsLeft_TextBox
        .rtfMetaData_02_Cast.Left = rightComponentsLeft_TextBox + 100
        
        .shaMetaData_02_Cast.Width = componentsWidth_Max
        .rtfMetaData_02_Cast.Width = componentsWidth_Max_Rtf
     
        
        .txtMetaData_00_Editor(1).Width = componentsWidth_Max
        .cboMetaData_00_Editor(1).Width = componentsWidth_Max
        
        .txtMetaData_00_Editor(2).Width = componentsWidth_Max
        .cboMetaData_00_Editor(2).Width = componentsWidth_Max
        
        'addnew
        .btnAddNewMetaData_02_Contributor.Left = leftButtonsLeft
        
        
        
         
        ' common
        .btnAddNewMetaData_02_OKCancel(0).Left = leftButtonsLeft_OK
        .btnAddNewMetaData_02_OKCancel(1).Left = leftButtonsLeft
        .txtAddNewMetaData_02.Width = componentsWidth_Max_AddNew
        
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_02: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub setMetaDataLayout_03(ByVal Index As Integer, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, _
                                 ByVal componentsWidth_Max As Single, _
                                 ByVal componentsWidth_Max_Rtf As Single, _
                                 ByVal componentsWidth_Max_DataCombo As Single, _
                                 ByVal componentsWidth_Max_AddNew As Single, _
                                 ByVal rightComponentsLeft_Label As Single, _
                                 ByVal rightComponentsLeft_TextBox As Single, _
                                 ByVal leftButtonsLeft As Single, _
                                 ByVal rightButtonsLeft As Single, _
                                 ByVal leftButtonsLeft_OK As Single, _
                                 ByVal rightButtonsLeft_OK As Single, _
                                 ByVal leftButtonsLeftModified1 As Single, _
                                 ByVal leftButtonsLeftModified1_OK As Single, _
                                 ByVal leftButtonsLeftModified2 As Single, _
                                 ByVal leftButtonsLeftModified2_OK As Single)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    With frm42MetaData
        ' 03_production left
        .pctForm(Index).Width = formWidth
        .pctForm(Index).Height = formHeight
        
        ' record
        .asxMetaData_03_RecordDate.Width = componentsWidth_Max
        .txtMetaData_03_RecordComputer.Width = componentsWidth_Max
        .txtMetaData_03_RecordMode.Width = componentsWidth_Max
        .txtMetaData_03_RecorderUser.Width = componentsWidth_Max
        
        ' record modify
        .asxMetaData_03_RecordModifyDate.Width = componentsWidth_Max
        .txtMetaData_03_RecordModifyComputer.Width = componentsWidth_Max
        .txtMetaData_03_RecordModifyMode.Width = componentsWidth_Max
        .txtMetaData_03_RecordModifyUser.Width = componentsWidth_Max
        
        ' source
        .txtMetaData_03_Source.Width = componentsWidth_Max
        .cboMetaData_03_Source.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_03_SourceHolder.Width = componentsWidth_Max
        .cboMetaData_03_SourceHolder.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_03_Quality.Width = componentsWidth_Max
        .cboMetaData_03_Quality.Width = componentsWidth_Max_DataCombo
        
        ' mfn
        .txtMetaData_03_MFNID.Width = componentsWidth_Max
        
        ' archive
        .txtMetaData_03_ArchiveRecorder.Width = componentsWidth_Max
        .cboMetaData_03_ArchiveRecorder.Width = componentsWidth_Max
        
        
        ' 03_production right
        ' data creation
        For i = .lblMetaData_03_Right.LBound To .lblMetaData_03_Right.UBound
            .lblMetaData_03_Right(i).Left = rightComponentsLeft_Label
        Next i
        
        .asxMetaData_03_DataCreationDate.Left = rightComponentsLeft_TextBox
        .txtMetaData_03_DataCreationComputer.Left = rightComponentsLeft_TextBox
        .txtMetaData_03_DataCreationMode.Left = rightComponentsLeft_TextBox
        .txtMetaData_03_DataCreationUser.Left = rightComponentsLeft_TextBox
        
        .asxMetaData_03_DataCreationDate.Width = componentsWidth_Max
        .txtMetaData_03_DataCreationComputer.Width = componentsWidth_Max
        .txtMetaData_03_DataCreationMode.Width = componentsWidth_Max
        .txtMetaData_03_DataCreationUser.Width = componentsWidth_Max
         
        ' data modify
        .asxMetaData_03_DataModifyDate.Left = rightComponentsLeft_TextBox
        .txtMetaData_03_DataModifyComputer.Left = rightComponentsLeft_TextBox
        .txtMetaData_03_DataModifyMode.Left = rightComponentsLeft_TextBox
        .txtMetaData_03_DataModifyUser.Left = rightComponentsLeft_TextBox
        
        .asxMetaData_03_DataModifyDate.Width = componentsWidth_Max
        .txtMetaData_03_DataModifyComputer.Width = componentsWidth_Max
        .txtMetaData_03_DataModifyMode.Width = componentsWidth_Max
        .txtMetaData_03_DataModifyUser.Width = componentsWidth_Max
        
         ' reviewer
         .txtMetaData_03_Reviewer.Left = rightComponentsLeft_TextBox
         .cboMetaData_03_Reviewer.Left = rightComponentsLeft_TextBox
         
         .txtMetaData_03_Reviewer.Width = componentsWidth_Max
         .cboMetaData_03_Reviewer.Width = componentsWidth_Max
         
         ' validity
         .asxMetaData_03_ValidityDate.Left = rightComponentsLeft_TextBox
         .asxMetaData_03_CopyrightExpirationDate.Left = rightComponentsLeft_TextBox
         
                 
        .dtpMetaData_03_ValidityDate.Left = rightComponentsLeft_TextBox + .asxMetaData_03_ValidityDate.Width + 10
        .dtpMetaData_03_CopyrightExpirationDate.Left = .dtpMetaData_03_ValidityDate.Left
        
        ' addnew
        .btnAddNewMetaData_03_Source.Left = leftButtonsLeft
        
        .btnAddNewMetaData_03_SourceHolder.Left = leftButtonsLeft
        
        .btnAddNewMetaData_03_Quality.Left = leftButtonsLeft
        
        ' common
        .btnAddNewMetaData_03_OKCancel(0).Left = leftButtonsLeft_OK
        .btnAddNewMetaData_03_OKCancel(1).Left = leftButtonsLeft
        .txtAddNewMetaData_03.Width = componentsWidth_Max_AddNew
        
        
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_03: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub setMetaDataLayout_05(ByVal Index As Integer, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, _
                                 ByVal componentsWidth_Max As Single, _
                                 ByVal componentsWidth_Max_Rtf As Single, _
                                 ByVal componentsWidth_Max_DataCombo As Single, _
                                 ByVal componentsWidth_Max_AddNew As Single, _
                                 ByVal rightComponentsLeft_Label As Single, _
                                 ByVal rightComponentsLeft_TextBox As Single, _
                                 ByVal leftButtonsLeft As Single, _
                                 ByVal rightButtonsLeft As Single, _
                                 ByVal leftButtonsLeft_OK As Single, _
                                 ByVal rightButtonsLeft_OK As Single, _
                                 ByVal leftButtonsLeftModified1 As Single, _
                                 ByVal leftButtonsLeftModified1_OK As Single, _
                                 ByVal leftButtonsLeftModified2 As Single, _
                                 ByVal leftButtonsLeftModified2_OK As Single)
On Error GoTo ErrorHandler

    With frm42MetaData
        '05_contact
        .pctForm(Index).Width = formWidth
        .pctForm(Index).Height = formHeight
        
        .txtMetaData_05_ContactType.Width = componentsWidth_Max
        .cboMetaData_05_ContactType.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_05_OriginPlace.Width = componentsWidth_Max
        .cboMetaData_05_OriginPlace.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_05_OriginTime.Width = componentsWidth_Max
        .cboMetaData_05_OriginTime.Width = componentsWidth_Max_DataCombo
         
        .txtMetaData_05_Rights.Width = componentsWidth_Max
        .cboMetaData_05_Rights.Width = componentsWidth_Max_DataCombo
        
        .txtMetaData_05_PermissionInternal.Width = componentsWidth_Max
        .cboMetaData_05_PermissionInternal.Width = componentsWidth_Max_DataCombo
         
        .txtMetaData_05_PermissionExternal.Width = componentsWidth_Max
        .cboMetaData_05_PermissionExternal.Width = componentsWidth_Max_DataCombo
        
        ' addnew
        .btnAddNewMetaData_05_ContactType.Left = leftButtonsLeftModified2
        
        .btnAddNewMetaData_05_OriginPlace.Left = leftButtonsLeftModified2
        
        .btnAddNewMetaData_05_OriginTime.Left = leftButtonsLeftModified2
        
        .btnAddNewMetaData_05_Rights.Left = leftButtonsLeftModified2
        
        .btnAddNewMetaData_05_PermissionInternal.Left = leftButtonsLeftModified2
        
        .btnAddNewMetaData_05_PermissionExternal.Left = leftButtonsLeftModified2
        
        
        ' common
        .btnAddNewMetaData_05_OKCancel(0).Left = leftButtonsLeftModified2_OK
        .btnAddNewMetaData_05_OKCancel(1).Left = leftButtonsLeftModified2
        .txtAddNewMetaData_05.Width = componentsWidth_Max_AddNew
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_05: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub setMetaDataLayout_07(ByVal Index As Integer, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, _
                                 ByVal componentsWidth_Max As Single, _
                                 ByVal componentsWidth_Max_Rtf As Single, _
                                 ByVal componentsWidth_Max_DataCombo As Single, _
                                 ByVal componentsWidth_Max_AddNew As Single, _
                                 ByVal rightComponentsLeft_Label As Single, _
                                 ByVal rightComponentsLeft_TextBox As Single, _
                                 ByVal leftButtonsLeft As Single, _
                                 ByVal rightButtonsLeft As Single, _
                                 ByVal leftButtonsLeft_OK As Single, _
                                 ByVal rightButtonsLeft_OK As Single, _
                                 ByVal leftButtonsLeftModified1 As Single, _
                                 ByVal leftButtonsLeftModified1_OK As Single, _
                                 ByVal leftButtonsLeftModified2 As Single, _
                                 ByVal leftButtonsLeftModified2_OK As Single)
On Error GoTo ErrorHandler

    With frm42MetaData
        '07_songs
        .pctForm(Index).Width = formWidth
        .pctForm(Index).Height = formHeight
        
        .cboMetaData_07_OwnerRadio.Width = componentsWidth_Max
        
        .txtMetaData_07_MainGroup.Width = componentsWidth_Max
        .cboMetaData_07_MainGroup.Width = componentsWidth_Max
        
        .txtMetaData_07_CLX_Title.Width = 7020
        
         
        .txtMetaData_07_Tempo.Width = componentsWidth_Max_DataCombo
        .cboMetaData_07_Tempo.Width = componentsWidth_Max_DataCombo
        
        .fraCategorySettings(0).Width = .cboMetaData_07_Style.Left + .cboMetaData_07_Style.Width  'songs
        .fraCategorySettings(1).Width = .fraCategorySettings(0).Width   ' jingles
        .fraCategorySettings(2).Width = formWidth ' clx
        '.fraCategorySettings(3).Width = .fraCategorySettings(0).Width   ' voices
        
        
        ' clx
        .txtMetaData_07_CLX(0).Width = 5880
        .txtMetaData_07_CLX(1).Width = .txtMetaData_07_CLX(0).Width
        '.txtMetaData_07_CLX(2) is underlay volume
        .txtMetaData_07_CLX(3).Width = .txtMetaData_07_CLX(0).Width
        .txtMetaData_07_CLX(4).Width = .txtMetaData_07_CLX(0).Width
        
       .btnMetaData_07_CLXListen(0).Left = .txtMetaData_07_CLX(0).Left + .txtMetaData_07_CLX(0).Width + 40
       .btnMetaData_07_CLXListen(1).Left = .btnMetaData_07_CLXListen(0).Left
       .btnMetaData_07_CLXListen(3).Left = .btnMetaData_07_CLXListen(0).Left
       .btnMetaData_07_CLXListen(4).Left = .btnMetaData_07_CLXListen(0).Left
       
       
       .btnMetaData_07_CLXDelete(0).Left = .btnMetaData_07_CLXListen(0).Left + .btnMetaData_07_CLXListen(0).Width + 40
       .btnMetaData_07_CLXDelete(1).Left = .btnMetaData_07_CLXDelete(0).Left
       .btnMetaData_07_CLXDelete(3).Left = .btnMetaData_07_CLXDelete(0).Left
       .btnMetaData_07_CLXDelete(4).Left = .btnMetaData_07_CLXDelete(0).Left
        
        resizeJinglesForCLXFlex
        
        .fraCuePoints.Width = .fraCategorySettings(0).Width
        
        .chkMetaData_07_SongIsVisible.Left = rightComponentsLeft_Label
        
        .fraDayFilter.Left = rightComponentsLeft_Label
         
        ' addnew
        '.btnAddNewMetaData_07_MainGroup.Left = leftButtonsLeft
        .btnAddNewMetaData_07_Style.Left = .fraCategorySettings(0).Left + .fraCategorySettings(0).Width
        
        
        ' common
        .btnAddNewMetaData_07_Tempo.Left = leftButtonsLeft
        .btnAddNewMetaData_07_Tempo.top = .fraCategorySettings(0).top + .txtMetaData_07_Tempo.top
        
        .btnAddNewMetaData_07_OKCancel(0).Left = leftButtonsLeft_OK
        .btnAddNewMetaData_07_OKCancel(1).Left = leftButtonsLeft
        .txtAddNewMetaData_07.Width = componentsWidth_Max_AddNew
        .txtAddNewMetaData_07_Songs.Width = componentsWidth_Max_DataCombo  ' reduced by a width of button
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataLayout_07: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
