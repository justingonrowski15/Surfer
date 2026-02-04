Option Strict Off
Option Explicit On
Module modComDB_MetaData_Layout
	
    '	Public defCaptionHeight As Single

    '	Public blnVisibleIfNotSong As Boolean

    '	Public Sub setMetaDataMenuButton(ByRef Index As Short)
    '		On Error GoTo ErrorHandler

    '		Dim i As Short


    '		With frm42MetaData
    '			For i = 0 To 8
    '				If i <> Index Then
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(i).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H808080)
    '					.btnMenu(i).TextColor = System.Drawing.Color.White
    '					.pctForm(i).Visible = False
    '				Else
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(i).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H80FF)
    '					.btnMenu(i).TextColor = System.Drawing.Color.White
    '					.pctForm(i).Visible = True
    '				End If
    '			Next i

    '			' act different if 10th index (trash management) it uses same holder as grouping: pctForm(8)
    '			Select Case Index

    '				Case 10
    '					' show trash management
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(10).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H80FF)
    '					.btnMenu(10).TextColor = System.Drawing.Color.White
    '					.pctForm(8).Visible = True

    '					' hide categorization
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(11).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H808080)
    '					.btnMenu(11).TextColor = System.Drawing.Color.White

    '					.pctForm(11).Visible = False
    '				Case 11
    '					' hide trash management
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(10).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H808080)
    '					.btnMenu(10).TextColor = System.Drawing.Color.White
    '					.pctForm(8).Visible = False

    '					' show categorization
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(11).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H80FF)
    '					.btnMenu(11).TextColor = System.Drawing.Color.White

    '					.pctForm(11).Visible = True

    '				Case Else
    '					' hide trash management
    '					If Index <> 8 Then
    '						.pctForm(8).Visible = False
    '					End If

    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(10).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H808080)
    '					.btnMenu(10).TextColor = System.Drawing.Color.White

    '					' hide categorization
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMenu(11).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H808080)
    '					.btnMenu(11).TextColor = System.Drawing.Color.White

    '					.pctForm(11).Visible = False '
    '			End Select

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataMenuButton: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Public Sub setMetaDataLayout_AtStart()
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		With frm42MetaData
    '			For i = 0 To 11
    '				If i <> 10 Then
    '					.pctForm(i).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.pctMenu.Left) + VB6.PixelsToTwipsX(.pctMenu.Width))
    '					.pctForm(i).Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.pctTop.Height))
    '				End If
    '			Next i

    '			'.fraCategorySettings(0).backColor = &HFFFFFF    'songs
    '			.fraCategorySettings(1).BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF) 'jingles
    '			.fraCategorySettings(2).BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF) 'clx
    '			'.fraCategorySettings(3).backColor = &HFFFFFF    'voices

    '			.fraCategorySettings(0).Left = VB6.TwipsToPixelsX(240)
    '			.fraCategorySettings(1).Left = VB6.TwipsToPixelsX(240)
    '			.fraCategorySettings(2).Left = VB6.TwipsToPixelsX(240)
    '			'.fraCategorySettings(3).Left = 240

    '			.fraCategorySettings(0).Top = VB6.TwipsToPixelsY(360)
    '			.fraCategorySettings(1).Top = VB6.TwipsToPixelsY(360)
    '			.fraCategorySettings(2).Top = VB6.TwipsToPixelsY(360)

    '			.fraCuePoints.Text = CStr(240)
    '			'.fraCategorySettings(3).top = 360

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_AtStart: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Public Sub setMetaDataCaptions_AtStart()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData
    '			'UPGRADE_ISSUE: VBControlExtender property btnFlagButton.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnFlagButton(0).ToolTipText = sysCaptions_common_expression(30) 'dalok
    '			'UPGRADE_ISSUE: VBControlExtender property btnFlagButton.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnFlagButton(1).ToolTipText = sysCaptions_common_expression(31) 'szignálok
    '			'UPGRADE_ISSUE: VBControlExtender property btnFlagButton.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnFlagButton(2).ToolTipText = sysCaptions_common_expression(33) 'clx
    '			'UPGRADE_ISSUE: VBControlExtender property btnFlagButton.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnFlagButton(3).ToolTipText = sysCaptions_common_expression(34) 'voice
    '			'UPGRADE_ISSUE: VBControlExtender property btnFlagButton.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnFlagButton(4).ToolTipText = sysCaptions_common_expression(50) 'reklámok

    '			' header
    '			.lblMetaDataHeader_Label(0).Text = sysCaptions_common_metadata(20)
    '			.lblMetaDataHeader_Label(1).Text = sysCaptions_common_metadata(21)
    '			.lblMetaDataHeader_Label(2).Text = sysCaptions_common_metadata(22)
    '			.lblMetaDataHeader_Label(3).Text = sysCaptions_common_metadata(23)
    '			.lblMetaDataHeader_Label(4).Text = sysCaptions_common_metadata(24)
    '			.lblMetaDataHeader_Label(5).Text = sysCaptions_common_metadata(25)

    '			' main buttons
    '			.btnMenu(0).Text = sysCaptions_common_metadata(31) ' "Alapadatok"
    '			.btnMenu(7).Text = sysCaptions_common_metadata(32) ' "Tulajdonságok"

    '			.btnMenu(1).Text = sysCaptions_common_metadata(33) ' "Tartalom"
    '			.btnMenu(2).Text = sysCaptions_common_metadata(34) ' "MSM"
    '			.btnMenu(3).Text = sysCaptions_common_metadata(35) ' "Gyártás"
    '			.btnMenu(4).Text = sysCaptions_common_metadata(36) ' Sugárzások
    '			.btnMenu(5).Text = sysCaptions_common_metadata(37) ' Kapcsolat
    '			.btnMenu(6).Text = sysCaptions_common_metadata(38) ' "Megjegyzés"
    '			.btnMenu(8).Text = sysCaptions_common_metadata(39) ' "Kategóriák"
    '			.btnMenu(9).Text = sysCaptions_common_metadata(40) ' "Cue pontok"
    '			.btnMenu(10).Text = sysCaptions_common_metadata(41) ' "Trash kezelés"

    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(0).ToolTipText = .btnMenu(0).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(7).ToolTipText = .btnMenu(7).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(1).ToolTipText = .btnMenu(1).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(2).ToolTipText = sysCaptions_common_metadata(45)
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(3).ToolTipText = .btnMenu(3).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(4).ToolTipText = .btnMenu(4).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(5).ToolTipText = .btnMenu(5).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(6).ToolTipText = .btnMenu(6).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(8).ToolTipText = .btnMenu(8).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(9).ToolTipText = .btnMenu(9).Text
    '			'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.btnMenu(10).ToolTipText = .btnMenu(10).Text

    '			' edit buttons
    '			.btnVoiceChange.Text = sysCaptions_common_metadata(55)
    '			.btnVoiceCancel.Text = sysCaptions_common_metadata(56)
    '			.btnVoiceEdit.Text = sysCaptions_common_metadata(57)
    '			.btnVoiceSave.Text = sysCaptions_common_metadata(58)
    '			.btnVoiceDelete.Text = sysCaptions_common_metadata(59)

    '			'fields
    '			'00_basic left
    '			.lblMetaData_00_Left(0).Text = sysCaptions_common_metadata(61)
    '			.lblMetaData_00_Left(5).Text = sysCaptions_common_metadata(62) ' "Fordított cím"
    '			.lblMetaData_00_Left(2).Text = sysCaptions_common_metadata(63) ' "Alternatív cím"
    '			.lblMetaData_00_Left(6).Text = sysCaptions_common_metadata(64) ' "Tétel cím"
    '			.lblMetaData_00_Left(21).Text = sysCaptions_common_metadata(65) ' "Minõsítés"

    '			.lblMetaData_00_Left(3).Text = sysCaptions_common_metadata(66) ' "Verzió"
    '			.lblMetaData_00_Left(13).Text = sysCaptions_common_metadata(67) ' "Külsõ ID"
    '			.lblMetaData_00_Left(1).Text = sysCaptions_common_metadata(68) ' "Ópusz szám"

    '			.lblMetaData_00_Left(22).Text = sysCaptions_common_metadata(69) ' "Rádió"
    '			.lblMetaData_00_Left(24).Text = sysCaptions_common_metadata(75) ' "Zsáner"
    '			.lblMetaData_00_Left(25).Text = sysCaptions_common_metadata(76) ' "Stílus"
    '			.lblMetaData_00_Left(26).Text = sysCaptions_common_metadata(77) ' "Nyelv"

    '			.lblMetaData_00_Left(27).Text = sysCaptions_common_metadata(78) ' "Származás"
    '			.lblMetaData_00_Left(28).Text = sysCaptions_common_metadata(79) ' "Korhatár"
    '			.lblMetaData_00_Left(29).Text = sysCaptions_common_metadata(80) ' "Mttv 83. §"
    '			.lblMetaData_00_Left(30).Text = sysCaptions_common_metadata(81) ' "Közszolgálat"
    '			.lblMetaData_00_Left(31).Text = sysCaptions_common_metadata(82) ' "Saját gyártás"
    '			.lblMetaData_00_Left(32).Text = sysCaptions_common_metadata(83) ' "Mûsorszám típ."

    '			.lblMetaData_03_Left(16).Text = sysCaptions_common_metadata(84) ' "Hanganyag"
    '			.lblMetaData_00_Left(9).Text = sysCaptions_common_metadata(85) ' "Idõtartam"
    '			.lblMetaData_00_Left(12).Text = sysCaptions_common_metadata(86) ' "File mérete"
    '			.lblMetaData_00_Left(10).Text = sysCaptions_common_metadata(87) ' "Formátum"
    '			.lblMetaData_00_Left(11).Text = sysCaptions_common_metadata(88) ' "Elérési útja"

    '			.optClassification(0).Text = sysCaptions_common_metadata(90) ' "Eredeti"
    '			.optClassification(1).Text = sysCaptions_common_metadata(91) ' "Változat"
    '			.optClassification(2).Text = sysCaptions_common_metadata(92) ' "Több mûbõl álló mix"

    '			.optOrigin(0).Text = sysCaptions_common_metadata(94) ' "Magyar"
    '			.optOrigin(1).Text = sysCaptions_common_metadata(93) ' "Külföldi"

    '			.optMttv(0).Text = sysCaptions_common_expression(11) ' Nem
    '			.optMttv(1).Text = sysCaptions_common_expression(10) 'Igen

    '			.optOwnProduction(0).Text = sysCaptions_common_expression(11) ' Nem
    '			.optOwnProduction(1).Text = sysCaptions_common_expression(10) ' Igen

    '			'00_basic right
    '			.lblMetaData_00_Right(0).Text = sysCaptions_common_metadata(95) ' "Elõadó 1"
    '			.lblMetaData_00_Right(1).Text = sysCaptions_common_metadata(96) ' "Elõadó 2"
    '			.lblMetaData_00_Right(2).Text = sysCaptions_common_metadata(97) ' "Elõadó 3"

    '			.lblMetaData_00_Right(4).Text = sysCaptions_common_metadata(98) ' "További"
    '			.lblMetaData_00_Right(5).Text = sysCaptions_common_metadata(99) ' "További"

    '			.lblMetaData_00_Right(3).Text = sysCaptions_common_metadata(100) ' "Elõadás módja"
    '			.lblMetaData_00_Right(7).Text = sysCaptions_common_metadata(101) '"Album"
    '			.lblMetaData_00_Right(8).Text = sysCaptions_common_metadata(102) 'Track sorszám
    '			.lblMetaData_00_Right(9).Text = sysCaptions_common_metadata(103) 'Kiadó
    '			.lblMetaData_00_Right(10).Text = sysCaptions_common_metadata(104) ' "Szerzõ 1"
    '			.lblMetaData_00_Right(11).Text = sysCaptions_common_metadata(105) ' "Szerzõ 2"
    '			.lblMetaData_00_Right(12).Text = sysCaptions_common_metadata(106) ' "Szerzõ 3"

    '			.lblMetaData_00_Right(14).Text = sysCaptions_common_metadata(107) ' "További"
    '			.lblMetaData_00_Right(6).Text = sysCaptions_common_metadata(108) ' "szerzõk"
    '			.lblMetaData_00_Right(13).Text = sysCaptions_common_metadata(109) '"Szerzõ szerepe"

    '			.lblMetaData_00_Middle(0).Text = sysCaptions_common_metadata(110) ' "Kiadás év/hó."

    '			.lblMetaData_00_Right(15).Text = sysCaptions_common_metadata(111) ' "Elsõ nap"
    '			.lblMetaData_00_Right(16).Text = sysCaptions_common_metadata(112) ' "Utolsó nap"
    '			.lblMetaData_00_Right(17).Text = sysCaptions_common_metadata(113) ' "Törlés dátuma"

    '			.btnInSoundLabel(4).Text = sysCaptions_common_metadata(114)
    '			.btnInSoundLabel(5).Text = sysCaptions_common_metadata(114)
    '			.btnInSoundLabel(6).Text = sysCaptions_common_metadata(114)

    '			'01_contents left
    '			.lblMetaData_01_Left(0).Text = sysCaptions_common_metadata(115) ' "Szöveg"
    '			.lblMetaData_01_Left(1).Text = sysCaptions_common_metadata(116) ' "Online kép"
    '			.lblMetaData_01_Left(2).Text = sysCaptions_common_metadata(117) ' "Elsõ elõadó"
    '			.lblMetaData_01_Left(3).Text = sysCaptions_common_metadata(120) '"Dal/kislemez"
    '			.lblPicture(0).Text = sysCaptions_common_metadata(121) ' "nincs kép"
    '			.lblPicture(1).Text = sysCaptions_common_metadata(121) ' "nincs kép"

    '			'01_contents right
    '			.lblMetaData_01_Right(1).Text = sysCaptions_common_metadata(122) ' "Mûfaj"
    '			.lblMetaData_01_Right(2).Text = sysCaptions_common_metadata(123) ' "Tárgyszavak"

    '			.lblMetaData_01_Right(0).Text = sysCaptions_common_metadata(124) ' "Rövid infó"
    '			.lblMetaData_01_Right(3).Text = sysCaptions_common_metadata(125) ' "Leírás"

    '			'07_songs left
    '			' songs
    '			.lblMetaData_07_Left(1).Text = sysCaptions_common_metadata(126) ' "Kiemelés"
    '			.lblMetaData_07_Left(14).Text = sysCaptions_common_metadata(127) ' "Fit"
    '			.lblMetaData_07_Left(3).Text = sysCaptions_common_metadata(128) ' "Tempó"
    '			.lblMetaData_07_Left(4).Text = sysCaptions_common_metadata(129) ' "Kezdés"
    '			.lblMetaData_07_Left(5).Text = sysCaptions_common_metadata(130) ' "Vége"
    '			.lblMetaData_07_Left(6).Text = sysCaptions_common_metadata(131) ' "Bpm"

    '			.lblMetaData_07_Left(7).Text = sysCaptions_common_metadata(156) ' "Cue pontok"

    '			'jingles
    '			.lblMetaData_07_Left(18).Text = sysCaptions_common_metadata(129) ' "Kezdés"
    '			.lblMetaData_07_Left(19).Text = sysCaptions_common_metadata(130) ' "Vége"

    '			'clx
    '			.lblMetaData_00_Left(35).Text = sysCaptions_common_metadata(157) ' "CLX címe"
    '			.lblMetaData_00_Left(15).Text = sysCaptions_common_metadata(158) ' "Referenc. hossz"

    '			.lblMetaData_00_Left(4).Text = sysCaptions_common_metadata(69) ' "Rádió"
    '			.lblMetaData_00_Left(7).Text = sysCaptions_common_metadata(73) ' "CLX kategória"

    '			.lblMetaData_00_Left(8).Text = sysCaptions_common_metadata(79) ' "Korhatár"
    '			.lblMetaData_00_Left(14).Text = sysCaptions_common_metadata(80) ' "Mttv 83. §"
    '			.lblMetaData_00_Left(33).Text = sysCaptions_common_metadata(82) ' "Saját gyártás."

    '			.lblMetaData_00_Left(23).Text = sysCaptions_common_metadata(81) ' "Közszolgálat"
    '			.lblMetaData_00_Left(34).Text = sysCaptions_common_metadata(83) ' "Mûsorszám típ."

    '			.optMttvCLX(0).Text = sysCaptions_common_expression(11) ' Nem
    '			.optMttvCLX(1).Text = sysCaptions_common_expression(10) ' Igen

    '			.optOwnProductionCLX(0).Text = sysCaptions_common_expression(11) ' Nem
    '			.optOwnProductionCLX(1).Text = sysCaptions_common_expression(10) ' Igen

    '			.lblMetaData_07_Left(20).Text = sysCaptions_common_metadata(159) 'Beállítások

    '			.lblMetaData_00_Left(16).Text = sysCaptions_common_metadata(160) ' "Kezdõ szignál"
    '			.lblMetaData_00_Left(17).Text = sysCaptions_common_metadata(161) ' "Aláfestõ zene"
    '			.lblMetaData_00_Left(18).Text = sysCaptions_common_metadata(162) ' "Aláfestõ kihalkítás"
    '			.lblMetaData_00_Left(19).Text = sysCaptions_common_metadata(163) ' "Elválasztó szignál"
    '			.lblMetaData_00_Left(20).Text = sysCaptions_common_metadata(164) ' "Lezáró szignál"

    '			'07_songs right
    '			.chkMetaData_07_SongIsVisible.Text = sysCaptions_common_metadata(145) ' "Adásban látható"
    '			.chkMetaData_07_JingleIsActing.Text = sysCaptions_common_metadata(146) ' "Automatikus szerkesztésben"
    '			.lblMetaData_07_Right(0).Text = sysCaptions_common_metadata(147) ' "Napszak filter"

    '			.cmdSetAllToFilled.Text = sysCaptions_common_metadata(150) ' "mind tilt"
    '			.cmdSetAllToEmpty.Text = sysCaptions_common_metadata(151) ' "mind eng."

    '			'02_msm left
    '			.lblMetaData_02_Left(0).Text = sysCaptions_common_metadata(170) ' "Közremûködõ"

    '			.lblMetaData_02_Left(1).Text = sysCaptions_common_metadata(171) ' "Közremûködõ"
    '			.lblMetaData_02_Left(2).Text = sysCaptions_common_metadata(172) ' "biográfiai "
    '			.lblMetaData_02_Left(3).Text = sysCaptions_common_metadata(173) ' "adatai"

    '			.lblMetaData_02_Left(4).Text = sysCaptions_common_metadata(174) ' "Közremûködõ"
    '			.lblMetaData_02_Left(5).Text = sysCaptions_common_metadata(175) ' "szerepe"

    '			.lblMetaData_02_Left(7).Text = sysCaptions_common_metadata(176) ' "Szerkesztõ"
    '			.lblMetaData_02_Left(8).Text = sysCaptions_common_metadata(177) ' "Szerkesztõ 2"

    '			'02_msm right
    '			.lblMetaData_02_Right(0).Text = sysCaptions_common_metadata(178) ' "Szereposztás"

    '			'03_production left
    '			.lblMetaData_03_Left(0).Text = sysCaptions_common_metadata(180) ' "Felvétel"
    '			.lblMetaData_03_Left(1).Text = sysCaptions_common_metadata(181) ' "Idõpont"
    '			.lblMetaData_03_Left(2).Text = sysCaptions_common_metadata(182) ' "Felvétel helye"
    '			.lblMetaData_03_Left(3).Text = sysCaptions_common_metadata(183) ' "Felvétel módja"
    '			.lblMetaData_03_Left(4).Text = sysCaptions_common_metadata(184) ' "Digitalizáló"
    '			.lblMetaData_03_Left(5).Text = sysCaptions_common_metadata(185) ' "Módosítás"
    '			.lblMetaData_03_Left(6).Text = sysCaptions_common_metadata(181) ' "Idõpont"
    '			.lblMetaData_03_Left(7).Text = sysCaptions_common_metadata(187) ' "Mód. helye"
    '			.lblMetaData_03_Left(8).Text = sysCaptions_common_metadata(188) ' "Mód. módja"
    '			.lblMetaData_03_Left(9).Text = sysCaptions_common_metadata(189) ' "Módosító"
    '			.lblMetaData_03_Left(10).Text = sysCaptions_common_metadata(190) ' "Forrás"
    '			.lblMetaData_03_Left(11).Text = sysCaptions_common_metadata(191) ' "Forráshordozó"
    '			.lblMetaData_03_Left(12).Text = sysCaptions_common_metadata(192) ' "Minõség"
    '			.lblMetaData_03_Left(13).Text = sysCaptions_common_metadata(193) ' "MFN azonosító"
    '			.lblMetaData_03_Left(14).Text = sysCaptions_common_metadata(194) ' "Archív objektum"
    '			.lblMetaData_03_Left(15).Text = sysCaptions_common_metadata(195) ' "rögzítõje"

    '			'03_production right
    '			.lblMetaData_03_Right(0).Text = sysCaptions_common_metadata(196) ' "Adatfelvitel"
    '			.lblMetaData_03_Right(1).Text = sysCaptions_common_metadata(181) ' "Idõpont"
    '			.lblMetaData_03_Right(2).Text = sysCaptions_common_metadata(197) ' "Adatf. helye"
    '			.lblMetaData_03_Right(3).Text = sysCaptions_common_metadata(198) ' "Adatf. módja"
    '			.lblMetaData_03_Right(4).Text = sysCaptions_common_metadata(199) ' "Adatok rögzítõje"
    '			.lblMetaData_03_Right(5).Text = sysCaptions_common_metadata(200) ' "Adatok módosítása
    '			.lblMetaData_03_Right(6).Text = sysCaptions_common_metadata(181) ' "Idõpont"
    '			.lblMetaData_03_Right(7).Text = sysCaptions_common_metadata(187) ' "Mód. helye"
    '			.lblMetaData_03_Right(8).Text = sysCaptions_common_metadata(188) ' "Mód. módja"
    '			.lblMetaData_03_Right(9).Text = sysCaptions_common_metadata(189) ' "Módosító"
    '			.lblMetaData_03_Right(10).Text = sysCaptions_common_metadata(201) '"Lektoráló"
    '			.lblMetaData_03_Right(11).Text = sysCaptions_common_metadata(202) ' "Érvényesség"
    '			.lblMetaData_03_Right(12).Text = sysCaptions_common_metadata(203) ' "dátuma"
    '			.lblMetaData_03_Right(13).Text = sysCaptions_common_metadata(204) ' "Szerzõi jog"
    '			.lblMetaData_03_Right(14).Text = sysCaptions_common_metadata(205) ' "lejárati dátuma"


    '			'04_ontheair left
    '			.lblMetaData_04_Left(0).Text = sysCaptions_common_metadata(210) ' "Elsõ sugárzás dátuma"
    '			.lblMetaData_04_Left(1).Text = sysCaptions_common_metadata(211) ' "Elsõ sugárzás idõpontja"
    '			.lblMetaData_04_Left(2).Text = sysCaptions_common_metadata(212) ' "Elõször sugárzó adó"
    '			.lblMetaData_04_Left(3).Text = sysCaptions_common_metadata(213) ' "Utolsó sugárzás"
    '			.lblMetaData_04_Left(4).Text = sysCaptions_common_metadata(214) ' "Utolsó sugárzás idõpont."
    '			.lblMetaData_04_Left(5).Text = sysCaptions_common_metadata(215) ' "Utolsó sugárzó adó"

    '			'04_ontheair right
    '			.lblMetaData_04_Right(0).Text = sysCaptions_common_metadata(216) ' "További sugárzás dátuma"
    '			.lblMetaData_04_Right(1).Text = sysCaptions_common_metadata(217) ' "További sugárzás idõpontja"
    '			.lblMetaData_04_Right(2).Text = sysCaptions_common_metadata(218) ' "További sugárzó adó"

    '			'05_contact
    '			.lblMetaData_05_Left(0).Text = sysCaptions_common_metadata(220) ' "Kapcsolat típusa"
    '			.lblMetaData_05_Left(1).Text = sysCaptions_common_metadata(221) ' "Származási hely"
    '			.lblMetaData_05_Left(2).Text = sysCaptions_common_metadata(222) ' "Származási idõ"
    '			.lblMetaData_05_Left(3).Text = sysCaptions_common_metadata(223) ' "Jogok"
    '			.lblMetaData_05_Left(4).Text = sysCaptions_common_metadata(224) ' "Jogosultság-belsõ"
    '			.lblMetaData_05_Left(5).Text = sysCaptions_common_metadata(225) ' "Jogosultság-külsõ"

    '			'06_remark
    '			.lblMetaData_06_Left(0).Text = sysCaptions_common_metadata(230) ' "Munkaszám"
    '			.lblMetaData_06_Left(1).Text = sysCaptions_common_metadata(231) ' "Kiegészítõ"
    '			.lblMetaData_06_Left(2).Text = sysCaptions_common_metadata(232) ' "információk"

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataCaptions_AtStart: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub
    '	Public Sub setMetaDataLayout_Preview()
    '		On Error GoTo ErrorHandler



    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_Preview: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Public Sub markMetaDataFlag(ByRef selectedFlag As String)
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData

    '			'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.btnFlagButton(0).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H404040)
    '			'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.btnFlagButton(1).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H404040)
    '			'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.btnFlagButton(2).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H404040)
    '			'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.btnFlagButton(3).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H404040)
    '			'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.btnFlagButton(4).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H404040)

    '			.btnFlagButton(0).TextColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
    '			.btnFlagButton(1).TextColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
    '			.btnFlagButton(2).TextColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
    '			.btnFlagButton(3).TextColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
    '			.btnFlagButton(4).TextColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)


    '			Select Case selectedFlag
    '				Case "D"
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnFlagButton(0).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&HFF)
    '				Case "S"
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnFlagButton(1).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&HFFFF)
    '					.btnFlagButton(1).TextColor = System.Drawing.Color.Black
    '				Case "C"
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnFlagButton(2).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
    '				Case "V"
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnFlagButton(3).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '					.btnFlagButton(3).TextColor = System.Drawing.Color.Black
    '				Case "R"
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnFlagButton(4).CtlBackColor = System.Drawing.ColorTranslator.FromOle(&H80FF)
    '					.btnFlagButton(4).TextColor = System.Drawing.Color.Black

    '			End Select
    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "markMetaDataFlag: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Public Sub setCueEditorVisibleLayout(ByRef toSetVisible As Boolean)
    '		On Error GoTo ErrorHandler

    '		'UPGRADE_ISSUE: App property App.LogMode was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="076C26E5-B7A9-4E77-B69C-B4448DF39E58"'
    '		If App.LogMode = 0 Then Debug.Print("setCueEditorVisibleLayout: " & toSetVisible)
    '		'Exit Sub

    '		With frm42MetaData
    '			.pctForm(9).Visible = toSetVisible
    '			'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.btnMenu(9).CtlEnabled = True

    '			.VScroll1.Visible = toSetVisible

    '			If toSetVisible = True Then
    '				.pctForm(9).BringToFront()
    '				.VScroll1.BringToFront()

    '				'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				setButton(.btnMenu(9), True, System.Drawing.ColorTranslator.ToOle(.btnMenu(9).CtlBackColor))
    '				'.btnMenu(9).backColor = &H80FF&

    '				setMetaDataLayout_Form()
    '				resizeCueEditor(.frmEmbedCueEditor)
    '			Else
    '				'.btnMenu(9).backColor = &H808080
    '				'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				setButton(.btnMenu(9), False, System.Drawing.ColorTranslator.ToOle(.btnMenu(9).CtlBackColor))
    '				setMetaDataLayout_AtStart()
    '			End If
    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setCueEditorVisibleLayout: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub


    '	Public Sub setMetaDataLayoutByFlag(ByRef selectedFlag As String)
    '		On Error GoTo ErrorHandler

    '		Dim blnVisibleIfNotCLX As Boolean
    '		Dim blnAllLayout As Boolean
    '		Dim sngNonSongsOffset As Single

    '		With frm42MetaData
    '			Select Case selectedFlag
    '				Case "D"
    '					metaDataLogObjectID = -2
    '					blnVisibleIfNotSong = True
    '					blnVisibleIfNotCLX = True
    '					blnAllLayout = True
    '					sngNonSongsOffset = 0

    '					'120, 600, 1080, 1560, 2040, 2520, 3000, 3480, 3960, 4440, 4920

    '					.btnMenu(0).Visible = True : .btnMenu(0).Top = VB6.TwipsToPixelsY(120)
    '					.btnMenu(7).Visible = True : .btnMenu(7).Top = VB6.TwipsToPixelsY(600)
    '					.btnMenu(1).Visible = True : .btnMenu(1).Top = VB6.TwipsToPixelsY(1080)
    '					.btnMenu(2).Visible = True : .btnMenu(2).Top = VB6.TwipsToPixelsY(1560)
    '					.btnMenu(3).Visible = True : .btnMenu(3).Top = VB6.TwipsToPixelsY(2040)
    '					.btnMenu(4).Visible = True : .btnMenu(4).Top = VB6.TwipsToPixelsY(2520)
    '					.btnMenu(5).Visible = True : .btnMenu(5).Top = VB6.TwipsToPixelsY(3000)
    '					.btnMenu(6).Visible = True : .btnMenu(6).Top = VB6.TwipsToPixelsY(3480)
    '					.btnMenu(8).Visible = True : .btnMenu(8).Top = VB6.TwipsToPixelsY(3960)
    '					.btnMenu(9).Visible = True : .btnMenu(9).Top = VB6.TwipsToPixelsY(4440)
    '					.btnMenu(10).Visible = True : .btnMenu(10).Top = VB6.TwipsToPixelsY(4920)

    '					If allowNewStuffs = True Then .btnMenu(11).Visible = True : .btnMenu(11).Top = VB6.TwipsToPixelsY(5400)


    '					'                setButton .btnMenu(0), True, .btnMenu(0).backColor
    '					'                setButton .btnMenu(1), True, .btnMenu(1).backColor
    '					'                setButton .btnMenu(2), True, .btnMenu(2).backColor
    '					'                setButton .btnMenu(3), True, .btnMenu(3).backColor
    '					'                setButton .btnMenu(4), True, .btnMenu(4).backColor
    '					'                setButton .btnMenu(5), True, .btnMenu(5).backColor
    '					'                setButton .btnMenu(6), True, .btnMenu(6).backColor
    '					'                setButton .btnMenu(7), True, .btnMenu(7).backColor
    '					'                setButton .btnMenu(8), True, .btnMenu(8).backColor
    '					'                setButton .btnMenu(9), True, .btnMenu(9).backColor
    '					'                setButton .btnMenu(10), True, .btnMenu(10).backColor
    '					'

    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(0), PERM_APP_12_mam_00_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(0).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(1), PERM_APP_12_mam_01_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(1).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(2), PERM_APP_12_mam_02_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(2).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(3), PERM_APP_12_mam_03_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(3).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(4), PERM_APP_12_mam_04_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(4).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(5), PERM_APP_12_mam_05_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(5).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(6), PERM_APP_12_mam_06_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(6).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(7), PERM_APP_12_mam_07_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(7).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(8), PERM_APP_12_mam_08_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(8).CtlBackColor))
    '					'setButton .btnMenu(9), PERM_APP_12_mam_09_D, .btnMenu(9).backColor
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(10), PERM_APP_12_mam_10_D, System.Drawing.ColorTranslator.ToOle(.btnMenu(10).CtlBackColor))


    '					'setButton .btnMenu(9), PERM_APP_12_mam_09_D, .btnMenu(9).backColor

    '					.lblMetaDataSoundType.Text = "D"
    '					.lblMetaDataSoundType.BackColor = System.Drawing.ColorTranslator.FromOle(&HFF) : .lblMetaDataSoundType.ForeColor = System.Drawing.Color.White
    '					.lblMetaDataType.Text = " " & sysCaptions_common_metadata(26) '" dal"

    '					.Text = "Media Asset Management: " & sysCaptions_common_expression(30)
    '					.btnMenu(7).Text = sysCaptions_common_metadata(32) '"Tulajdonságok"
    '					'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '					.btnMenu(7).ToolTipText = sysCaptions_common_metadata(42) ' "Dal tulajdonságai"


    '					.fraCategorySettings(0).Visible = True
    '					.fraCategorySettings(1).Visible = False ' jingles
    '					.fraCategorySettings(2).Visible = False 'clx
    '					'.fraCategorySettings(3).Visible = False 'voices

    '					.fraCuePoints.Visible = True
    '					.fraCuePoints.Top = VB6.TwipsToPixelsY(3000)
    '					.fraDayFilter.Visible = True
    '					.fraSoundFileOptions.Visible = True

    '					.lblMetaData_07_MainGroup.Text = sysCaptions_common_metadata(71) '"Dal kategória"

    '					' online picture
    '					.lblMetaData_01_Left(1).Visible = True
    '					.lblMetaData_01_Left(2).Visible = True : .lblMetaData_01_Left(2).Text = sysCaptions_common_metadata(117) '
    '					.lblMetaData_01_Left(3).Visible = True

    '					.pctPicture(0).Visible = True
    '					.pctPicture(1).Visible = True
    '					.cmdPicture(0).Visible = True
    '					.cmdPicture(1).Visible = True

    '					.btnInSoundLabel(11).Visible = True ' category
    '					.btnVoiceNew.Text = sysCaptions_common_metadata(50) '"Új dal"

    '					.chkMetaData_07_SongIsVisible.Visible = True


    '				Case "S"
    '					metaDataLogObjectID = -3
    '					blnVisibleIfNotSong = False
    '					blnVisibleIfNotCLX = True
    '					blnAllLayout = True
    '					sngNonSongsOffset = 3840 - 240 'album-performer1

    '					.btnMenu(0).Visible = True : .btnMenu(0).Top = VB6.TwipsToPixelsY(120)
    '					.btnMenu(7).Visible = True : .btnMenu(7).Top = VB6.TwipsToPixelsY(600)
    '					.btnMenu(1).Visible = True : .btnMenu(1).Top = VB6.TwipsToPixelsY(1080)
    '					.btnMenu(2).Visible = True : .btnMenu(2).Top = VB6.TwipsToPixelsY(1560)
    '					.btnMenu(3).Visible = True : .btnMenu(3).Top = VB6.TwipsToPixelsY(2040)
    '					.btnMenu(4).Visible = True : .btnMenu(4).Top = VB6.TwipsToPixelsY(2520)
    '					.btnMenu(5).Visible = True : .btnMenu(5).Top = VB6.TwipsToPixelsY(3000)
    '					.btnMenu(6).Visible = True : .btnMenu(6).Top = VB6.TwipsToPixelsY(3480)
    '					.btnMenu(8).Visible = True : .btnMenu(8).Top = VB6.TwipsToPixelsY(3960)
    '					.btnMenu(9).Visible = True : .btnMenu(10).Top = VB6.TwipsToPixelsY(4440)
    '					.btnMenu(10).Visible = True : .btnMenu(10).Top = VB6.TwipsToPixelsY(4920)
    '					If allowNewStuffs = True Then .btnMenu(11).Visible = True : .btnMenu(11).Top = VB6.TwipsToPixelsY(5400)

    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(0), PERM_APP_12_mam_00_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(0).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(1), PERM_APP_12_mam_01_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(1).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(2), PERM_APP_12_mam_02_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(2).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(3), PERM_APP_12_mam_03_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(3).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(4), PERM_APP_12_mam_04_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(4).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(5), PERM_APP_12_mam_05_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(5).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(6), PERM_APP_12_mam_06_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(6).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(7), PERM_APP_12_mam_07_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(7).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(8), PERM_APP_12_mam_08_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(8).CtlBackColor))
    '					'setButton .btnMenu(9), PERM_APP_12_mam_09_S, .btnMenu(9).backColor
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(10), PERM_APP_12_mam_10_S, System.Drawing.ColorTranslator.ToOle(.btnMenu(10).CtlBackColor))


    '					.lblMetaDataSoundType.Text = "S"
    '					.lblMetaDataSoundType.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFF) : .lblMetaDataSoundType.ForeColor = System.Drawing.Color.Black
    '					.lblMetaDataType.Text = sysCaptions_common_metadata(27) & " " 'szignál"

    '					.Text = "Media Asset Management: " & sysCaptions_common_expression(31)
    '					.btnMenu(7).Text = sysCaptions_common_metadata(32) '"Tulajdonságok"
    '					'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '					.btnMenu(7).ToolTipText = sysCaptions_common_metadata(43) ' "Szignál tulajdonságai"

    '					'.fraFirstDay.top = 2160

    '					.fraCategorySettings(0).Visible = False ' songs
    '					.fraCategorySettings(1).Visible = True
    '					.fraCategorySettings(2).Visible = False 'clx
    '					'.fraCategorySettings(3).Visible = False 'voices

    '					.fraCuePoints.Visible = True
    '					.fraCuePoints.Top = VB6.TwipsToPixelsY(1560)
    '					.fraDayFilter.Visible = True
    '					.fraSoundFileOptions.Visible = True

    '					.lblMetaData_07_MainGroup.Text = sysCaptions_common_metadata(72) ' "Szignál kategória"

    '					' online picture
    '					.lblMetaData_01_Left(1).Visible = False
    '					.lblMetaData_01_Left(2).Visible = False
    '					.lblMetaData_01_Left(3).Visible = False

    '					.pctPicture(0).Visible = False
    '					.pctPicture(1).Visible = False
    '					.cmdPicture(0).Visible = False
    '					.cmdPicture(1).Visible = False

    '					.btnInSoundLabel(11).Visible = False ' category
    '					.btnVoiceNew.Text = sysCaptions_common_metadata(51) '"Új szignál"

    '					.chkMetaData_07_SongIsVisible.Visible = True


    '				Case "C"
    '					metaDataLogObjectID = -4
    '					blnVisibleIfNotSong = False
    '					blnVisibleIfNotCLX = False
    '					blnAllLayout = True
    '					sngNonSongsOffset = 3840 - 240 'album-performer1

    '					.btnMenu(0).Visible = False
    '					.btnMenu(7).Visible = True : .btnMenu(7).Top = VB6.TwipsToPixelsY(120)
    '					.btnMenu(1).Visible = False
    '					.btnMenu(2).Visible = False
    '					.btnMenu(3).Visible = False
    '					.btnMenu(4).Visible = False
    '					.btnMenu(5).Visible = False
    '					.btnMenu(6).Visible = False
    '					.btnMenu(8).Visible = True : .btnMenu(8).Top = VB6.TwipsToPixelsY(600)
    '					.btnMenu(9).Visible = False
    '					.btnMenu(10).Visible = True : .btnMenu(10).Top = VB6.TwipsToPixelsY(1080)
    '					.btnMenu(11).Visible = False

    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(7), PERM_APP_12_mam_07_C, System.Drawing.ColorTranslator.ToOle(.btnMenu(7).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(8), PERM_APP_12_mam_08_C, System.Drawing.ColorTranslator.ToOle(.btnMenu(8).CtlBackColor))

    '					.lblMetaDataSoundType.Text = "C"
    '					.lblMetaDataSoundType.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF) : .lblMetaDataSoundType.ForeColor = System.Drawing.Color.White
    '					.lblMetaDataType.Text = sysCaptions_common_metadata(28) & " " 'clx"

    '					.Text = "Media Asset Management: " & sysCaptions_common_expression(33)

    '					.btnMenu(7).Text = sysCaptions_common_metadata(32) '"Tulajdonságok"
    '					'UPGRADE_ISSUE: VBControlExtender property btnMenu.ToolTipText was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '					.btnMenu(7).ToolTipText = sysCaptions_common_metadata(44) ' "Összetett mûsorelem tulajdonságai"

    '					'.fraFirstDay.top = 1680

    '					.fraCategorySettings(0).Visible = False ' songs
    '					.fraCategorySettings(1).Visible = False ' jingles
    '					.fraCategorySettings(2).Visible = True
    '					'.fraCategorySettings(3).Visible = False 'voices

    '					.fraCuePoints.Visible = False
    '					.fraDayFilter.Visible = False
    '					.fraSoundFileOptions.Visible = False

    '					.lblMetaData_07_MainGroup.Text = sysCaptions_common_metadata(73) ' "CLX kategória"

    '					.pctPicture(0).Visible = False
    '					.pctPicture(1).Visible = False
    '					.cmdPicture(0).Visible = False
    '					.cmdPicture(1).Visible = False

    '					.btnInSoundLabel(11).Visible = False ' category
    '					.btnVoiceNew.Text = sysCaptions_common_metadata(52) '"Új CLX"

    '					.chkMetaData_07_SongIsVisible.Visible = False

    '				Case "V"
    '					metaDataLogObjectID = -5
    '					blnVisibleIfNotSong = False
    '					blnVisibleIfNotCLX = True
    '					blnAllLayout = True
    '					sngNonSongsOffset = 3840 - 240 'album-performer1

    '					.btnMenu(0).Visible = True : .btnMenu(0).Top = VB6.TwipsToPixelsY(120)
    '					.btnMenu(1).Visible = True : .btnMenu(1).Top = VB6.TwipsToPixelsY(600)
    '					.btnMenu(2).Visible = True : .btnMenu(2).Top = VB6.TwipsToPixelsY(1080)
    '					.btnMenu(3).Visible = True : .btnMenu(3).Top = VB6.TwipsToPixelsY(1560)
    '					.btnMenu(4).Visible = True : .btnMenu(4).Top = VB6.TwipsToPixelsY(2040)
    '					.btnMenu(5).Visible = True : .btnMenu(5).Top = VB6.TwipsToPixelsY(2520)
    '					.btnMenu(6).Visible = True : .btnMenu(6).Top = VB6.TwipsToPixelsY(3000)
    '					.btnMenu(8).Visible = True : .btnMenu(8).Top = VB6.TwipsToPixelsY(3480)
    '					.btnMenu(9).Visible = False
    '					.btnMenu(10).Visible = True : .btnMenu(10).Top = VB6.TwipsToPixelsY(3960)
    '					.btnMenu(11).Visible = False

    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(0), PERM_APP_12_mam_00_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(0).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(1), PERM_APP_12_mam_01_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(1).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(2), PERM_APP_12_mam_02_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(2).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(3), PERM_APP_12_mam_03_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(3).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(4), PERM_APP_12_mam_04_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(4).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(5), PERM_APP_12_mam_05_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(5).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(6), PERM_APP_12_mam_06_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(6).CtlBackColor))
    '					'setButton .btnMenu(7), PERM_APP_12_mam_07_V, .btnMenu(7).backColor
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(8), PERM_APP_12_mam_08_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(8).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(10), PERM_APP_12_mam_10_V, System.Drawing.ColorTranslator.ToOle(.btnMenu(10).CtlBackColor))

    '					.lblMetaDataSoundType.Text = "V"
    '					.lblMetaDataSoundType.BackColor = System.Drawing.ColorTranslator.FromOle(&HC000) : .lblMetaDataSoundType.ForeColor = System.Drawing.Color.White
    '					.lblMetaDataType.Text = sysCaptions_common_metadata(29) & " " 'voice"

    '					.Text = "Media Asset Management: " & sysCaptions_common_expression(34)

    '					'.fraFirstDay.top = 1680

    '					.fraCategorySettings(0).Visible = False ' songs
    '					.fraCategorySettings(1).Visible = False ' jingles
    '					.fraCategorySettings(2).Visible = False 'clx

    '					.fraCuePoints.Visible = False
    '					.fraDayFilter.Visible = False
    '					.fraSoundFileOptions.Visible = True

    '					.lblMetaData_07_MainGroup.Text = sysCaptions_common_metadata(74) '"Voice kategória"


    '					' online picture
    '					.lblMetaData_01_Left(1).Visible = True
    '					.lblMetaData_01_Left(2).Visible = True : .lblMetaData_01_Left(2).Text = ""
    '					.lblMetaData_01_Left(3).Visible = False

    '					.pctPicture(0).Visible = True
    '					.pctPicture(1).Visible = False
    '					.cmdPicture(0).Visible = True
    '					.cmdPicture(1).Visible = False

    '					.btnInSoundLabel(11).Visible = False ' category
    '					.btnVoiceNew.Text = sysCaptions_common_metadata(53) '"Új voice"

    '					.chkMetaData_07_SongIsVisible.Visible = False

    '				Case "R"
    '					metaDataLogObjectID = -6
    '					blnVisibleIfNotSong = False
    '					blnVisibleIfNotCLX = True
    '					blnAllLayout = True
    '					sngNonSongsOffset = 3840 - 240 'album-performer1

    '					.btnMenu(0).Visible = True : .btnMenu(0).Top = VB6.TwipsToPixelsY(120)
    '					.btnMenu(1).Visible = True : .btnMenu(1).Top = VB6.TwipsToPixelsY(600)
    '					.btnMenu(2).Visible = True : .btnMenu(2).Top = VB6.TwipsToPixelsY(1080)
    '					.btnMenu(3).Visible = True : .btnMenu(3).Top = VB6.TwipsToPixelsY(1560)
    '					.btnMenu(4).Visible = True : .btnMenu(4).Top = VB6.TwipsToPixelsY(2040)
    '					.btnMenu(5).Visible = True : .btnMenu(5).Top = VB6.TwipsToPixelsY(2520)
    '					.btnMenu(6).Visible = True : .btnMenu(6).Top = VB6.TwipsToPixelsY(3000)
    '					.btnMenu(8).Visible = False
    '					.btnMenu(9).Visible = False
    '					.btnMenu(10).Visible = False
    '					.btnMenu(11).Visible = False

    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(0), PERM_APP_12_mam_00_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(0).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(1), PERM_APP_12_mam_01_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(1).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(2), PERM_APP_12_mam_02_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(2).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(3), PERM_APP_12_mam_03_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(3).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(4), PERM_APP_12_mam_04_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(4).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(5), PERM_APP_12_mam_05_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(5).CtlBackColor))
    '					'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					setButton(.btnMenu(6), PERM_APP_12_mam_06_R, System.Drawing.ColorTranslator.ToOle(.btnMenu(6).CtlBackColor))


    '					.lblMetaDataSoundType.Text = "R"
    '					.lblMetaDataSoundType.BackColor = System.Drawing.ColorTranslator.FromOle(&H80FF) : .lblMetaDataSoundType.ForeColor = System.Drawing.Color.White
    '					.lblMetaDataType.Text = sysCaptions_common_metadata(30) & " " 'voice"

    '					.Text = "Media Asset Management: " & sysCaptions_common_expression(50)


    '					'.fraFirstDay.top = 1680

    '					.fraCategorySettings(0).Visible = False ' songs
    '					.fraCategorySettings(1).Visible = False ' jingles
    '					.fraCategorySettings(2).Visible = False 'clx

    '					.fraCuePoints.Visible = False
    '					.fraDayFilter.Visible = False
    '					.fraSoundFileOptions.Visible = True

    '					.lblMetaData_07_MainGroup.Text = "" 'Reklám kategória"

    '					' online picture
    '					.lblMetaData_01_Left(1).Visible = False
    '					.lblMetaData_01_Left(2).Visible = False
    '					.lblMetaData_01_Left(3).Visible = False

    '					.pctPicture(0).Visible = False
    '					.pctPicture(1).Visible = False
    '					.cmdPicture(0).Visible = False
    '					.cmdPicture(1).Visible = False

    '					.btnInSoundLabel(11).Visible = False ' category
    '					.btnVoiceNew.Text = sysCaptions_common_metadata(54) '"Új reklám"

    '					.chkMetaData_07_SongIsVisible.Visible = True
    '			End Select


    '			If selectedFlag <> "C" Then

    '			Else

    '			End If

    '			' radio and category
    '			If selectedFlag <> "R" Then
    '				.lblMetaData_00_Left(22).Visible = True
    '				.lblMetaData_07_MainGroup.Visible = True

    '				.cboMetaData_07_OwnerRadio.Visible = True
    '				.txtMetaData_07_MainGroup.Visible = True
    '			Else
    '				.lblMetaData_00_Left(22).Visible = False
    '				.lblMetaData_07_MainGroup.Visible = False

    '				.cboMetaData_07_OwnerRadio.Visible = False
    '				.txtMetaData_07_MainGroup.Visible = False
    '			End If


    '			'        '00_basic
    '			'        setMetaDataThisComponentLayout "titlealt", blnVisibleIfNotSong, 0, 0
    '			'        setMetaDataThisComponentLayout "version", blnVisibleIfNotSong, 0, 0
    '			'        setMetaDataThisComponentLayout "extid", blnVisibleIfNotSong, 0, 0
    '			'
    '			'
    '			'
    '			'        ' performers
    '			'        setMetaDataThisComponentLayout "performer1", blnVisibleIfNotSong, 240, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "performer2", blnVisibleIfNotSong, 720, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "performer3", blnVisibleIfNotSong, 1200, sngNonSongsOffset
    '			'
    '			'        setMetaDataThisComponentLayout "collab0", blnVisibleIfNotSong, 720, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "collab1", blnVisibleIfNotSong, 1200, sngNonSongsOffset
    '			'
    '			'        setMetaDataThisComponentLayout "performerrole", blnVisibleIfNotSong, 1680, sngNonSongsOffset
    '			'
    '			'        setMetaDataThisComponentLayout "additionalperformers", blnVisibleIfNotSong, 2160, sngNonSongsOffset
    '			'
    '			'        If selectedFlag <> "D" Then
    '			'            setMetaDataThisComponentLayout "language", blnAllLayout, 2880, 2640
    '			'        Else
    '			'            setMetaDataThisComponentLayout "language", blnAllLayout, 2880, sngNonSongsOffset
    '			'        End If
    '			'
    '			'        setMetaDataThisComponentLayout "album", blnVisibleIfNotSong, 3840, sngNonSongsOffset
    '			'
    '			'        ' year
    '			'        setMetaDataThisComponentLayout "year", blnVisibleIfNotCLX, 4320, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "publisher", blnVisibleIfNotCLX, 4800, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "author1", blnVisibleIfNotCLX, 5280, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "author2", blnVisibleIfNotCLX, 5760, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "author3", blnVisibleIfNotCLX, 6240, sngNonSongsOffset
    '			'        setMetaDataThisComponentLayout "authorrole", blnVisibleIfNotCLX, 6720, sngNonSongsOffset
    '			'
    '			'        '07_songs
    '			'        setMetaDataThisComponentLayoutSongsCategory "songs-category", blnVisibleIfNotSong, 2160, sngNonSongsOffset


    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayoutByFlag: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub


    '	Private Sub setMetaDataThisComponentLayout(ByRef componentIs As String, ByRef toVisible As Boolean, ByRef topPosition As Single, ByRef minusOffset As Single)
    '		On Error GoTo ErrorHandler

    '		Dim topPositionMinusOffset As Single

    '		topPositionMinusOffset = topPosition - minusOffset

    '		With frm42MetaData
    '			Select Case componentIs
    '				Case "titlealt"
    '					.lblMetaData_00_Left(2).Visible = toVisible
    '					.txtMetaData_00_Title(2).Visible = toVisible
    '				Case "version"
    '					.lblMetaData_00_Left(3).Visible = toVisible
    '					.txtMetaData_00_Title(4).Visible = toVisible

    '				Case "extid"
    '					If metaDataFlagIs = "D" Or metaDataFlagIs = "S" Then
    '						.lblMetaData_00_Left(13).Visible = True
    '						.txtMetaData_00_ExtID.Visible = True
    '					Else
    '						.lblMetaData_00_Left(13).Visible = False
    '						.txtMetaData_00_ExtID.Visible = False
    '					End If

    '				Case "performer1"
    '					.lblMetaData_00_Right(0).Visible = toVisible
    '					.txtMetaData_00_Performer(1).Visible = toVisible

    '					.lblMetaData_00_Right(0).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Performer(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Performer(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Performer(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "performer2"
    '					.lblMetaData_00_Right(1).Visible = toVisible
    '					.txtMetaData_00_Performer(2).Visible = toVisible

    '					.lblMetaData_00_Right(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Performer(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Performer(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Performer(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "performer3"
    '					.lblMetaData_00_Right(2).Visible = toVisible
    '					.txtMetaData_00_Performer(3).Visible = toVisible

    '					.lblMetaData_00_Right(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Performer(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Performer(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Performer(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "collab0"
    '					.cboCollab(0).Visible = toVisible
    '					.cboCollab(0).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '				Case "collab1"
    '					.cboCollab(1).Visible = toVisible
    '					.cboCollab(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "performerrole"
    '					.lblMetaData_00_Right(3).Visible = toVisible
    '					.cboMetaData_00_Role.Visible = toVisible

    '					.lblMetaData_00_Right(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Role.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "additionalperformers"
    '					.lblMetaData_00_Right(4).Visible = toVisible
    '					.txtMetaData_00_AdditionalPerformers.Visible = toVisible
    '					.lblMetaData_00_Right(5).Visible = toVisible

    '					.lblMetaData_00_Right(4).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_AdditionalPerformers.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_AdditionalPerformers.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.lblMetaData_00_Right(5).Top = VB6.TwipsToPixelsY(topPositionMinusOffset + 240)

    '				Case "language"
    '					.lblMetaData_00_Right(6).Visible = toVisible
    '					.txtMetaData_00_Language.Visible = toVisible

    '					.lblMetaData_00_Right(6).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Language.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Language.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Language.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "album"
    '					.lblMetaData_00_Right(7).Visible = toVisible
    '					.txtMetaData_00_Album.Visible = toVisible

    '					.lblMetaData_00_Right(7).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Album.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Album.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Album.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "year"
    '					.lblMetaData_00_Right(8).Visible = toVisible
    '					.txtMetaData_00_Year.Visible = toVisible

    '					.lblMetaData_00_Right(8).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Year.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "publisher"
    '					.lblMetaData_00_Right(9).Visible = toVisible
    '					.txtMetaData_00_Publisher.Visible = toVisible

    '					.lblMetaData_00_Right(9).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Publisher.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Publisher.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Publisher.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)


    '				Case "author1"

    '					.lblMetaData_00_Right(10).Visible = toVisible
    '					.txtMetaData_00_Author(1).Visible = toVisible

    '					.lblMetaData_00_Right(10).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Author(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Author(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Author(1).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "author2"
    '					.lblMetaData_00_Right(11).Visible = toVisible
    '					.txtMetaData_00_Author(2).Visible = toVisible

    '					.lblMetaData_00_Right(11).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Author(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Author(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Author(2).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "author3"
    '					.lblMetaData_00_Right(12).Visible = toVisible
    '					.txtMetaData_00_Author(3).Visible = toVisible

    '					.lblMetaData_00_Right(12).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_Author(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.cboMetaData_00_Author(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.btnAddNewMetaData_00_Author(3).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)

    '				Case "authorrole"
    '					.lblMetaData_00_Right(13).Visible = toVisible
    '					.txtMetaData_00_AuthorRole.Visible = toVisible

    '					.lblMetaData_00_Right(13).Top = VB6.TwipsToPixelsY(topPositionMinusOffset)
    '					.txtMetaData_00_AuthorRole.Top = VB6.TwipsToPixelsY(topPositionMinusOffset)



    '			End Select
    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataThisComponentLayout: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataThisComponentLayoutSongsCategory(ByRef componentIs As String, ByRef toVisible As Boolean, ByRef topPosition As Single, ByRef minusOffset As Single)
    '		On Error GoTo ErrorHandler

    '		Dim topPositionMinusOffset As Single

    '		topPositionMinusOffset = topPosition - minusOffset

    '		With frm42MetaData
    '			Select Case componentIs
    '				'07_songs
    '				Case "songs-category"

    '					.chkMetaData_07_SongIsVisible.Visible = toVisible
    '					.chkMetaData_07_SongIsActing.Visible = toVisible

    '					.lblMetaData_07_Left(15).Visible = toVisible
    '					.lblMetaData_07_Left(10).Visible = toVisible
    '					.lblMetaData_07_Left(11).Visible = toVisible

    '					.txtMetaData_07_EndCue.Visible = toVisible
    '					.txtMetaData_07_LoopStart.Visible = toVisible
    '					.txtMetaData_07_LoopEnd.Visible = toVisible
    '					.txtMetaData_07_HookStart.Visible = toVisible
    '					.txtMetaData_07_HookEnd.Visible = toVisible

    '					If metaDataFlagIs = "D" Then
    '						.chkMetaData_07_JingleIsActing.Visible = False

    '						' cue points
    '						.fraCuePoints.Top = VB6.TwipsToPixelsY(3840)
    '						.fraCuePoints.Width = VB6.TwipsToPixelsX(6255)

    '						.fraDayFilter.Top = VB6.TwipsToPixelsY(720)
    '					Else
    '						.chkMetaData_07_JingleIsActing.Visible = True
    '						' cue points
    '						.fraCuePoints.Top = VB6.TwipsToPixelsY(2200)
    '						.fraCuePoints.Width = VB6.TwipsToPixelsX(2500)

    '						.fraDayFilter.Top = VB6.TwipsToPixelsY(400)
    '					End If

    '			End Select
    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataThisComponentLayoutSongsCategory: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Public Sub enableOrDisableMetaDataControls(ByRef toEnable As Boolean)
    '		On Error GoTo ErrorHandler

    '		Dim backColor As Integer
    '		Dim toLock As Boolean
    '		Dim buttonColor As Integer

    '		Dim toEnableIfNotSong As Boolean

    '		If toEnable = True Then
    '			backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)
    '			buttonColor = &HC000
    '			toLock = False
    '		Else
    '			backColor = &HE0E0E0
    '			buttonColor = &HE0E0E0
    '			toLock = True
    '		End If

    '		If toEnable = True Then
    '			toEnableIfNotSong = blnVisibleIfNotSong
    '		Else
    '			toEnableIfNotSong = False
    '		End If

    '		With frm42MetaData
    '			' 00_basic
    '			' left
    '			.txtMetaData_00_Title(0).ReadOnly = toLock : .txtMetaData_00_Title(0).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Title(1).ReadOnly = toLock : .txtMetaData_00_Title(1).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Title(2).ReadOnly = toLock : .txtMetaData_00_Title(2).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Title(3).ReadOnly = toLock : .txtMetaData_00_Title(3).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Title(4).ReadOnly = toLock : .txtMetaData_00_Title(4).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			'.txtMetaData_00_TitleType.Locked = toLock: .txtMetaData_00_TitleType.backColor = backColor
    '			'.cboMetaData_00_TitleType.Visible = toEnable

    '			.optClassification(0).Enabled = toEnable
    '			.optClassification(1).Enabled = toEnable
    '			.optClassification(2).Enabled = toEnable



    '			.txtMetaData_00_ExtID.ReadOnly = toLock : .txtMetaData_00_ExtID.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_OpusNr.ReadOnly = toLock : .txtMetaData_00_OpusNr.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.cboMetaData_07_OwnerRadio.Locked = toLock : .cboMetaData_07_OwnerRadio.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_07_MainGroup.ReadOnly = toLock : .txtMetaData_07_MainGroup.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_07_MainGroup.Visible = toEnable : .cboMetaData_07_MainGroup.BringToFront()


    '			.txtMetaData_00_Genre.ReadOnly = toLock : .txtMetaData_00_Genre.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Genre.Visible = False ': .cboMetaData_00_Genre.ZOrder 0

    '			.txtMetaData_07_Style.ReadOnly = toLock : .txtMetaData_07_Style.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_07_Style.Visible = toEnable : .cboMetaData_07_Style.BringToFront()

    '			'.btnAddNewMetaData_07_MainGroup.Visible = toEnableIfNotSong
    '			.btnAddNewMetaData_07_Style.Visible = toEnable

    '			.txtMetaData_00_Language.ReadOnly = toLock : .txtMetaData_00_Language.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Language.Visible = toEnable

    '			.optOrigin(0).Enabled = toEnable
    '			.optOrigin(1).Enabled = toEnable

    '			.cbo_00_Ages.Locked = toLock : .cbo_00_Ages.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.optMttv(0).Enabled = toEnable
    '			.optMttv(1).Enabled = toEnable

    '			.cboMetaData_00_PublicService.Locked = toLock : .cboMetaData_00_PublicService.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.optOwnProduction(0).Enabled = toEnable
    '			.optOwnProduction(1).Enabled = toEnable

    '			.cbo_00_ProgramType.Locked = toLock : .cbo_00_ProgramType.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			'Debug.Print "toEnableIfNotSong: " & toEnableIfNotSong

    '			' right
    '			.txtMetaData_00_Performer(1).ReadOnly = toLock : .txtMetaData_00_Performer(1).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Performer(2).ReadOnly = toLock : .txtMetaData_00_Performer(2).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Performer(3).ReadOnly = toLock : .txtMetaData_00_Performer(3).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)


    '			If metaDataFlagIs = "C" Then
    '				.cboMetaData_00_Performer(1).Visible = toEnableIfNotSong 'False
    '				.cboMetaData_00_Performer(2).Visible = toEnableIfNotSong 'False
    '				.cboMetaData_00_Performer(3).Visible = toEnableIfNotSong 'False
    '			Else
    '				If toLock = False Then
    '					.cboMetaData_00_Performer(1).Visible = True
    '					.cboMetaData_00_Performer(2).Visible = True
    '					.cboMetaData_00_Performer(3).Visible = True
    '				Else
    '					.cboMetaData_00_Performer(1).Visible = False
    '					.cboMetaData_00_Performer(2).Visible = False
    '					.cboMetaData_00_Performer(3).Visible = False
    '				End If
    '			End If

    '			.cboCollab(0).Locked = toLock : .cboCollab(0).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboCollab(1).Locked = toLock : .cboCollab(1).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.cboMetaData_00_Role.Locked = toLock : .cboMetaData_00_Role.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_00_AdditionalPerformers.ReadOnly = toLock : .txtMetaData_00_AdditionalPerformers.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)



    '			.txtMetaData_00_Album.ReadOnly = toLock : .txtMetaData_00_Album.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Album.Visible = toEnableIfNotSong

    '			.txtMetaData_00_TrackNr.ReadOnly = toLock : .txtMetaData_00_TrackNr.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_00_Year.ReadOnly = toLock : .txtMetaData_00_Year.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_00_Month.ReadOnly = toLock : .txtMetaData_00_Month.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)


    '			.txtMetaData_00_Publisher.ReadOnly = toLock : .txtMetaData_00_Publisher.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Publisher.Visible = toEnable


    '			.txtMetaData_00_Author(1).ReadOnly = toLock : .txtMetaData_00_Author(1).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Author(1).Visible = toEnable

    '			.txtMetaData_00_Author(2).ReadOnly = toLock : .txtMetaData_00_Author(2).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Author(2).Visible = toEnable

    '			.txtMetaData_00_Author(3).ReadOnly = toLock : .txtMetaData_00_Author(3).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Author(3).Visible = toEnable

    '			.txtMetaData_00_AdditionalAuthors.ReadOnly = toLock : .txtMetaData_00_AdditionalAuthors.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_00_AuthorRole.ReadOnly = toLock : .txtMetaData_00_AuthorRole.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)


    '			.dtpMetaData_00_FirstDay.Enabled = toEnable
    '			.dtpMetaData_00_LastDay.Enabled = toEnable
    '			.dtpMetaData_00_DayOfDeletion.Enabled = toEnable

    '			' 00 addnew
    '			'.btnAddNewMetaData_00_TitleType.Visible = toEnable
    '			.btnAddNewMetaData_00_Language.Visible = toEnable

    '			.btnAddNewMetaData_00_Performer(1).Visible = toEnable
    '			.btnAddNewMetaData_00_Performer(2).Visible = toEnable
    '			.btnAddNewMetaData_00_Performer(3).Visible = toEnable

    '			.btnAddNewMetaData_00_AdditionalPerformers.Visible = toEnable

    '			.btnAddNewMetaData_00_Album.Visible = toEnable
    '			.btnAddNewMetaData_00_Publisher.Visible = toEnable

    '			.btnAddNewMetaData_00_Author(1).Visible = toEnable
    '			.btnAddNewMetaData_00_Author(2).Visible = toEnable
    '			.btnAddNewMetaData_00_Author(3).Visible = toEnable


    '			' 01_contents
    '			.rtfMetaData_01_Text.ReadOnly = toLock : .rtfMetaData_01_Text.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.shaMetaData_01_Text.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.rtfMetaData_01_Description.ReadOnly = toLock : .rtfMetaData_01_Description.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.shaMetaData_01_Description.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_01_ShortInfo.ReadOnly = toLock : .txtMetaData_01_ShortInfo.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_01_Genre.ReadOnly = toLock : .txtMetaData_01_Genre.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_01_Genre.Visible = toEnable

    '			.txtMetaData_01_KeyWords.ReadOnly = toLock : .txtMetaData_01_KeyWords.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			' 01 addnew
    '			.btnAddNewMetaData_01_Genre.Visible = toEnable


    '			' 02_msm
    '			.txtMetaData_02_Contributor.ReadOnly = toLock : .txtMetaData_02_Contributor.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_02_Contributor.Visible = toEnable

    '			.rtfMetaData_02_ContributorData.ReadOnly = toLock : .rtfMetaData_02_ContributorData.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.shaMetaData_02_ContributorData.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_02_ContributorRole.ReadOnly = toLock : .txtMetaData_02_ContributorRole.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			'.shaMetaData_02_ContributorRole.backColor = backColor

    '			.rtfMetaData_02_Cast.ReadOnly = toLock : .rtfMetaData_02_Cast.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.shaMetaData_02_Cast.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			' 02 addnew
    '			.btnAddNewMetaData_02_Contributor.Visible = toEnable

    '			.txtMetaData_00_Editor(1).ReadOnly = toLock : .txtMetaData_00_Editor(1).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Editor(1).Visible = toEnable

    '			.txtMetaData_00_Editor(2).ReadOnly = toLock : .txtMetaData_00_Editor(2).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_00_Editor(2).Visible = toEnable


    '			' 03_production
    '			.txtMetaData_03_Source.ReadOnly = toLock : .txtMetaData_03_Source.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_03_Source.Visible = toEnable

    '			.txtMetaData_03_SourceHolder.ReadOnly = toLock : .txtMetaData_03_SourceHolder.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_03_SourceHolder.Visible = toEnable

    '			.txtMetaData_03_MFNID.ReadOnly = toLock : .txtMetaData_03_MFNID.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_03_Quality.Visible = toEnable

    '			.txtMetaData_03_ArchiveRecorder.ReadOnly = toLock : .txtMetaData_03_ArchiveRecorder.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_03_ArchiveRecorder.Visible = toEnable

    '			.txtMetaData_03_Reviewer.ReadOnly = toLock : .txtMetaData_03_Reviewer.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_03_Reviewer.Visible = toEnable

    '			' 03 addnew
    '			.btnAddNewMetaData_03_Source.Visible = toEnable
    '			.btnAddNewMetaData_03_SourceHolder.Visible = toEnable
    '			.btnAddNewMetaData_03_Quality.Visible = toEnable


    '			'04_ontheair
    '			.dtpMetaData_04_OnAirFirstDate.Enabled = toEnable
    '			.txtMetaData_04_OnAirFirstTime.Enabled = toEnable : .txtMetaData_04_OnAirFirstTime.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_04_OnAirFirstRadio.ReadOnly = toLock : .txtMetaData_04_OnAirFirstRadio.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_04_OnAirFirstRadio.Visible = toEnable

    '			.dtpMetaData_04_OnAirLastDate.Enabled = toEnable
    '			.txtMetaData_04_OnAirLastTime.Enabled = toEnable : .txtMetaData_04_OnAirLastTime.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_04_OnAirLastRadio.ReadOnly = toLock : .txtMetaData_04_OnAirLastRadio.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_04_OnAirLastRadio.Visible = toEnable

    '			.dtpMetaData_04_OnAirFurtherDate.Enabled = toEnable
    '			.txtMetaData_04_OnAirFurtherTime.Enabled = toEnable : .txtMetaData_04_OnAirFurtherTime.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_04_OnAirFurtherRadio.ReadOnly = toLock : .txtMetaData_04_OnAirFurtherRadio.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_04_OnAirFurtherRadio.Visible = toEnable

    '			'05_contact
    '			.txtMetaData_05_ContactType.ReadOnly = toLock : .txtMetaData_05_ContactType.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_05_ContactType.Visible = toEnable

    '			.txtMetaData_05_OriginPlace.ReadOnly = toLock : .txtMetaData_05_OriginPlace.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_05_OriginPlace.Visible = toEnable

    '			.txtMetaData_05_OriginTime.ReadOnly = toLock : .txtMetaData_05_OriginTime.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_05_OriginTime.Visible = toEnable

    '			.txtMetaData_05_Rights.ReadOnly = toLock : .txtMetaData_05_Rights.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_05_Rights.Visible = toEnable

    '			.txtMetaData_05_PermissionInternal.ReadOnly = toLock : .txtMetaData_05_PermissionInternal.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_05_PermissionInternal.Visible = toEnable

    '			.txtMetaData_05_PermissionExternal.ReadOnly = toLock : .txtMetaData_05_PermissionExternal.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_05_PermissionExternal.Visible = toEnable

    '			.btnAddNewMetaData_05_ContactType.Visible = toEnable
    '			.btnAddNewMetaData_05_OriginPlace.Visible = toEnable
    '			.btnAddNewMetaData_05_OriginTime.Visible = toEnable
    '			.btnAddNewMetaData_05_Rights.Visible = toEnable
    '			.btnAddNewMetaData_05_PermissionInternal.Visible = toEnable
    '			.btnAddNewMetaData_05_PermissionExternal.Visible = toEnable

    '			'06_remark
    '			.txtMetaData_06_JobNumber.ReadOnly = toLock : .txtMetaData_06_JobNumber.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.rtfMetaData_06_AdditionalInformation.ReadOnly = toLock : .rtfMetaData_06_AdditionalInformation.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.shaMetaData_06_AdditionalInformation.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			'07_songs



    '			.cboMetaData_07_HighCat.Locked = toLock : .cboMetaData_07_HighCat.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.cboMetaData_07_Fit.Locked = toLock : .cboMetaData_07_Fit.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)



    '			.txtMetaData_07_Tempo.ReadOnly = toLock : .txtMetaData_07_Tempo.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_07_Tempo.Visible = toEnable

    '			.cboMetaData_07_StartingMode.Locked = toLock : .cboMetaData_07_StartingMode.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_07_EndingMode.Locked = toLock : .cboMetaData_07_EndingMode.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_07_StartTempo.ReadOnly = toLock : .txtMetaData_07_StartTempo.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_07_EndTempo.ReadOnly = toLock : .txtMetaData_07_EndTempo.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_07_Bpm.ReadOnly = toLock : .txtMetaData_07_Bpm.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.chkMetaData_07_SongIsVisible.Enabled = toEnable
    '			.chkMetaData_07_SongIsActing.Enabled = toEnable

    '			.chkMetaData_07_JingleIsActing.Enabled = toEnable

    '			.cmdSetAllToEmpty.Visible = toEnableIfNotSong
    '			.cmdSetAllToFilled.Visible = toEnableIfNotSong



    '			.btnAddNewMetaData_07_Tempo.Visible = toEnableIfNotSong

    '			.txtMetaData_07_CLX_Title.ReadOnly = toLock : .txtMetaData_07_CLX_Title.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.txtMetaData_07_CLX_ReferenceLength.Enabled = toEnable : .txtMetaData_07_CLX_ReferenceLength.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.cboMetaData_07_OwnerRadio_CLX.Locked = toLock : .cboMetaData_07_OwnerRadio_CLX.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.txtMetaData_07_MainGroup_CLX.ReadOnly = toLock : .txtMetaData_07_MainGroup_CLX.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			.cboMetaData_07_MainGroup_CLX.Visible = toEnable : .cboMetaData_07_MainGroup_CLX.BringToFront()


    '			.cbo_00_Ages_CLX.Locked = toLock : .cbo_00_Ages_CLX.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)

    '			.optMttvCLX(0).Enabled = toEnable
    '			.optMttvCLX(1).Enabled = toEnable

    '			.cboMetaData_00_PublicService_CLX.Locked = toLock : .cboMetaData_00_PublicService_CLX.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)


    '			.optOwnProductionCLX(0).Enabled = toEnable
    '			.optOwnProductionCLX(1).Enabled = toEnable

    '			.cboMetaData_00_ProgramType_CLX.Locked = toLock : .cboMetaData_00_ProgramType_CLX.BackColor = System.Drawing.ColorTranslator.FromOle(backColor)


    '			.updCLXUnderVol.Enabled = toEnable


    '			If CDbl(.txtMetaData_07_CLX(0).Tag) > 0 Then
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(0).CtlEnabled = True
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(0).CtlEnabled = True
    '			Else
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(0).CtlEnabled = False
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(0).CtlEnabled = False
    '			End If

    '			If CDbl(.txtMetaData_07_CLX(1).Tag) > 0 Then
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(1).CtlEnabled = True
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(1).CtlEnabled = True
    '			Else
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(1).CtlEnabled = False
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(1).CtlEnabled = False
    '			End If

    '			If CDbl(.txtMetaData_07_CLX(3).Tag) > 0 Then
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(3).CtlEnabled = True
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(3).CtlEnabled = True
    '			Else
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(3).CtlEnabled = False
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(3).CtlEnabled = False
    '			End If

    '			If CDbl(.txtMetaData_07_CLX(4).Tag) > 0 Then
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(4).CtlEnabled = True
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(4).CtlEnabled = True
    '			Else
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXListen(4).CtlEnabled = False
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMetaData_07_CLXDelete(4).CtlEnabled = False
    '			End If


    '			If toEnable = False Then
    '				.txtMetaData_07_CLX(0).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '				.txtMetaData_07_CLX(1).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '				.txtMetaData_07_CLX(2).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '				.txtMetaData_07_CLX(3).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '				.txtMetaData_07_CLX(4).BackColor = System.Drawing.ColorTranslator.FromOle(backColor)
    '			Else
    '				.txtMetaData_07_CLX(0).BackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '				.txtMetaData_07_CLX(1).BackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '				.txtMetaData_07_CLX(2).BackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '				.txtMetaData_07_CLX(3).BackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '				.txtMetaData_07_CLX(4).BackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '			End If

    '			'UPGRADE_ISSUE: App property App.LogMode was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="076C26E5-B7A9-4E77-B69C-B4448DF39E58"'
    '			If App.LogMode = 0 Then Debug.Print("enableOrDisableMetaDataControls: " & toEnable)

    '			If toEnable = True Then
    '				If metaDataFlagIs = "D" Or metaDataFlagIs = "S" Then
    '					If sFileExist((.txtMetaData_00_Path.Text)) = True Then
    '						'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '						setButton(.btnMenu(9), True, System.Drawing.ColorTranslator.ToOle(.btnMenu(9).CtlBackColor))
    '						'.btnMenu(9).Visible = True
    '					Else
    '						'.btnMenu(9).Enabled = True
    '						'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '						setButton(.btnMenu(9), False, System.Drawing.ColorTranslator.ToOle(.btnMenu(9).CtlBackColor))
    '						'.btnMenu(9).Visible = False
    '					End If
    '				End If
    '			Else
    '				'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				.btnMenu(9).CtlEnabled = True
    '				setCueEditorVisibleLayout(False)
    '				'UPGRADE_NOTE: BackColor was upgraded to CtlBackColor. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '				setButton(.btnMenu(9), False, System.Drawing.ColorTranslator.ToOle(.btnMenu(9).CtlBackColor))
    '				'.btnMenu(9).Visible = False
    '			End If



    '			' hide addnew components
    '			.txtAddNewMetaData_00.Visible = False
    '			.txtAddNewMetaData_01.Visible = False
    '			.txtAddNewMetaData_02.Visible = False
    '			.txtAddNewMetaData_03.Visible = False
    '			.txtAddNewMetaData_05.Visible = False
    '			.txtAddNewMetaData_07.Visible = False

    '			.btnAddNewMetaData_00_OKCancel(0).Visible = False
    '			.btnAddNewMetaData_00_OKCancel(1).Visible = False

    '			.btnAddNewMetaData_01_OKCancel(0).Visible = False
    '			.btnAddNewMetaData_01_OKCancel(1).Visible = False

    '			.btnAddNewMetaData_02_OKCancel(0).Visible = False
    '			.btnAddNewMetaData_02_OKCancel(1).Visible = False

    '			.btnAddNewMetaData_03_OKCancel(0).Visible = False
    '			.btnAddNewMetaData_03_OKCancel(1).Visible = False

    '			.btnAddNewMetaData_05_OKCancel(0).Visible = False
    '			.btnAddNewMetaData_05_OKCancel(1).Visible = False

    '			.btnAddNewMetaData_07_OKCancel(0).Visible = False
    '			.btnAddNewMetaData_07_OKCancel(1).Visible = False

    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "enableOrDisableMetaDataControls: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub setMetaDataControlValues(ByRef direction As String)
    '10: On Error GoTo ErrorHandler

    '20: With frm42MetaData
    '30: Select Case direction
    '				Case "clear"

    '					' header
    '40: .lblMetaDataTitle.Text = ""
    '50: .lblMetaDataID.Tag = 0
    '60: .lblMetaDataID.Text = ""

    '70: .lblMetaDataType.Tag = ""
    '80: .lblMetaDataType.Text = ""

    '90: .lblMetaDataCreatedUpdated(0).Text = ""
    '100: .lblMetaDataCreatedUpdated(1).Text = ""

    '					' 00_basic
    '					' left
    '110: .txtMetaData_00_Title(0).Text = ""
    '120: .txtMetaData_00_Title(1).Text = ""
    '130: .txtMetaData_00_Title(2).Text = ""
    '140: .txtMetaData_00_Title(3).Text = ""
    '150: .txtMetaData_00_Title(4).Text = ""

    '					'.txtMetaData_00_TitleType.text = ""
    '					'.cboMetaData_00_TitleType.text = ""

    '160: .optClassification(0).Checked = False
    '170: .optClassification(1).Checked = False
    '180: .optClassification(2).Checked = False

    '190: .txtMetaData_00_ExtID.Text = ""
    '200: .txtMetaData_00_OpusNr.Text = ""

    '210: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_OwnerRadio.CtlText = ""

    '220: .txtMetaData_07_MainGroup.Text = ""
    '230: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_MainGroup.CtlText = ""

    '240: .txtMetaData_00_Genre.Text = ""
    '250: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Genre.CtlText = ""

    '260: .txtMetaData_07_Style.Text = ""
    '270: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_Style.CtlText = ""

    '280: .txtMetaData_00_Language.Text = ""
    '290: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Language.CtlText = ""

    '300: .optOrigin(0).Checked = False
    '310: .optOrigin(1).Checked = False

    '320: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cbo_00_Ages.CtlText = ""

    '330: .optMttv(0).Checked = False
    '340: .optMttv(1).Checked = False

    '350: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_PublicService.CtlText = ""

    '360: .optOwnProduction(0).Checked = False
    '370: .optOwnProduction(1).Checked = False

    '380: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cbo_00_ProgramType.CtlText = ""

    '390: .txtMetaData_00_Length.Text = ""
    '400: .txtMetaData_00_Format.Text = ""
    '410: .txtMetaData_00_Path.Text = ""
    '420: .txtMetaData_00_FileLength.Text = ""
    '430: .btnListenSound.Visible = False
    '440: .btnExportSound.Visible = False



    '					' right
    '450: .txtMetaData_00_Performer(1).Text = ""
    '460: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Performer(1).CtlText = ""

    '470: .txtMetaData_00_Performer(2).Text = ""
    '480: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Performer(2).CtlText = ""

    '490: .txtMetaData_00_Performer(3).Text = ""
    '500: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Performer(3).CtlText = ""

    '510: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboCollab(0).CtlText = ""
    '520: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboCollab(1).CtlText = ""

    '530: .txtMetaData_00_AdditionalPerformers.Text = ""

    '540: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Role.CtlText = ""

    '550: .txtMetaData_00_Album.Text = ""
    '560: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Album.CtlText = ""

    '570: .txtMetaData_00_TrackNr.Text = ""

    '580: .txtMetaData_00_Year.Text = CStr(0)
    '590: .txtMetaData_00_Month.Text = CStr(0)



    '600: .txtMetaData_00_Publisher.Text = ""
    '610: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Publisher.CtlText = ""


    '620: .txtMetaData_00_Author(1).Text = ""
    '630: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Author(1).CtlText = ""

    '640: .txtMetaData_00_Author(2).Text = ""
    '650: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Author(2).CtlText = ""

    '660: .txtMetaData_00_Author(3).Text = ""
    '670: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Author(3).CtlText = ""

    '680: .txtMetaData_00_AdditionalAuthors.Text = ""

    '690: .txtMetaData_00_AuthorRole.Text = ""

    '700: .asxMetaData_00_FirstDay.Text = ""
    '710: .asxMetaData_00_LastDay.Text = ""
    '720: .asxMetaData_00_DayOfDeletion.Text = ""

    '730: .lblMetaData_00_Status.BackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '					' 01_contents
    '740: .rtfMetaData_01_Text.Text = ""
    '750: .txtMetaData_01_ShortInfo.Text = ""

    '760: .txtMetaData_01_Genre.Text = ""
    '770: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_01_Genre.CtlText = ""

    '780: .txtMetaData_01_KeyWords.Text = ""

    '790: .rtfMetaData_01_Description.Text = ""


    '					' 02_msm
    '800: .txtMetaData_02_Contributor.Text = ""
    '810: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_02_Contributor.CtlText = ""

    '820: .rtfMetaData_02_ContributorData.Text = ""

    '830: .txtMetaData_02_ContributorRole.Text = ""

    '840: .rtfMetaData_02_Cast.Text = ""

    '850: .txtMetaData_00_Editor(1).Text = ""
    '860: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Editor(1).CtlText = ""

    '870: .txtMetaData_00_Editor(2).Text = ""
    '880: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_Editor(2).CtlText = ""

    '					' 03_production
    '890: .asxMetaData_03_RecordDate.Text = ""
    '900: .txtMetaData_03_RecordComputer.Text = ""
    '910: .txtMetaData_03_RecordMode.Text = ""
    '920: .txtMetaData_03_RecorderUser.Text = ""

    '930: .asxMetaData_03_RecordModifyDate.Text = ""
    '940: .txtMetaData_03_RecordModifyComputer.Text = ""
    '950: .txtMetaData_03_RecordModifyMode.Text = ""
    '960: .txtMetaData_03_RecordModifyUser.Text = ""

    '970: .asxMetaData_03_DataCreationDate.Text = ""
    '980: .txtMetaData_03_DataCreationComputer.Text = ""
    '990: .txtMetaData_03_DataCreationMode.Text = ""
    '1000: .txtMetaData_03_DataCreationUser.Text = ""

    '1010: .asxMetaData_03_DataModifyDate.Text = ""
    '1020: .txtMetaData_03_DataModifyComputer.Text = ""
    '1030: .txtMetaData_03_DataModifyMode.Text = ""
    '1040: .txtMetaData_03_DataModifyUser.Text = ""


    '1050: .txtMetaData_03_Source.Text = ""
    '1060: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_03_Source.CtlText = ""

    '1070: .txtMetaData_03_SourceHolder.Text = ""
    '1080: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_03_SourceHolder.CtlText = ""

    '1090: .txtMetaData_03_MFNID.Text = ""

    '1100: .txtMetaData_03_Quality.Text = ""
    '1110: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_03_Quality.CtlText = ""

    '1120: .txtMetaData_03_ArchiveRecorder.Text = ""
    '1130: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_03_ArchiveRecorder.CtlText = ""

    '					' 03 right
    '1140: .txtMetaData_03_Reviewer.Text = ""
    '1150: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_03_Reviewer.CtlText = ""

    '1160: .asxMetaData_03_ValidityDate.Text = ""
    '1170: .asxMetaData_03_CopyrightExpirationDate.Text = ""


    '					'04_ontheair
    '1180: .asxMetaData_04_OnAirFirstDate.Text = ""
    '1190: .txtMetaData_04_OnAirFirstTime.Text = ""
    '1200: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_04_OnAirFirstRadio.CtlText = ""

    '1210: .asxMetaData_04_OnAirLastDate.Text = ""
    '1220: .txtMetaData_04_OnAirLastTime.Text = ""
    '1230: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_04_OnAirLastRadio.CtlText = ""

    '1240: .asxMetaData_04_OnAirFurtherDate.Text = ""
    '1250: .txtMetaData_04_OnAirFurtherTime.Text = ""
    '1260: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_04_OnAirFurtherRadio.CtlText = ""

    '					'05_contact
    '1270: .txtMetaData_05_ContactType.Text = ""
    '1280: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_05_ContactType.CtlText = ""

    '1290: .txtMetaData_05_OriginPlace.Text = ""
    '1300: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_05_OriginPlace.CtlText = ""

    '1310: .txtMetaData_05_OriginTime.Text = ""
    '1320: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_05_OriginTime.CtlText = ""

    '1330: .txtMetaData_05_Rights.Text = ""
    '1340: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_05_Rights.CtlText = ""

    '1350: .txtMetaData_05_PermissionInternal.Text = ""
    '1360: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_05_PermissionInternal.CtlText = ""

    '1370: .txtMetaData_05_PermissionExternal.Text = ""
    '1380: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_05_PermissionExternal.CtlText = ""

    '					'06_remark
    '1390: .txtMetaData_06_JobNumber.Text = ""
    '1400: .rtfMetaData_06_AdditionalInformation.Text = ""

    '					'07_songs


    '1410: .txtMetaData_07_CLX_Title.Text = ""
    '1420: .txtMetaData_07_CLX_ReferenceLength.Text = "00:00"


    '1430: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_OwnerRadio_CLX.CtlText = ""


    '1440: .txtMetaData_07_MainGroup_CLX.Text = ""
    '1450: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_MainGroup_CLX.CtlText = ""

    '1460: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cbo_00_Ages_CLX.CtlText = ""


    '1470: .optMttvCLX(0).Checked = False
    '1480: .optMttvCLX(1).Checked = False

    '1490: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_PublicService_CLX.CtlText = ""

    '1500: .optOwnProductionCLX(0).Checked = False
    '1510: .optOwnProductionCLX(1).Checked = False

    '1520: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_00_ProgramType_CLX.CtlText = ""

    '1530: 'UPGRADE_ISSUE: VBControlExtender method updCLXUnderVol.value was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="076C26E5-B7A9-4E77-B69C-B4448DF39E58"'
    '					.updCLXUnderVol.value = 0

    '1540: .txtMetaData_07_CLX(0).Text = ""
    '1550: .txtMetaData_07_CLX(1).Text = ""
    '1560: .txtMetaData_07_CLX(3).Text = ""
    '1570: .txtMetaData_07_CLX(4).Text = ""

    '1580: .txtMetaData_07_CLX(0).Tag = 0
    '1590: .txtMetaData_07_CLX(1).Tag = 0
    '1600: .txtMetaData_07_CLX(3).Tag = 0
    '1610: .txtMetaData_07_CLX(4).Tag = 0

    '1620: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXListen(0).CtlEnabled = False
    '1630: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXListen(1).CtlEnabled = False
    '1640: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXListen(3).CtlEnabled = False
    '1650: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXListen(4).CtlEnabled = False

    '1660: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXDelete(0).CtlEnabled = False
    '1670: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXDelete(1).CtlEnabled = False
    '1680: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXDelete(3).CtlEnabled = False
    '1690: 'UPGRADE_NOTE: Enabled was upgraded to CtlEnabled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.btnMetaData_07_CLXDelete(4).CtlEnabled = False


    '1700: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_HighCat.CtlText = ""

    '1710: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_Fit.CtlText = ""



    '1720: .txtMetaData_07_Tempo.Text = ""
    '1730: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_Tempo.CtlText = ""

    '1740: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_StartingMode.CtlText = ""
    '1750: 'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '					.cboMetaData_07_EndingMode.CtlText = ""

    '1760: .txtMetaData_07_StartTempo.Text = ""
    '1770: .txtMetaData_07_EndTempo.Text = ""

    '1780: .txtMetaData_07_Bpm.Text = ""

    '1790: .txtMetaData_07_StartCue.Text = ""
    '1800: .txtMetaData_07_StartCue.Tag = 0

    '1810: .txtMetaData_07_Intro1.Text = ""
    '1820: .txtMetaData_07_Intro1.Tag = 0

    '1830: .txtMetaData_07_NextCue.Text = ""
    '1840: .txtMetaData_07_NextCue.Tag = 0

    '1850: .txtMetaData_07_FadeCue.Text = ""
    '1860: .txtMetaData_07_FadeCue.Tag = 0

    '1870: .txtMetaData_07_LoopStart.Text = ""
    '1880: .txtMetaData_07_LoopStart.Tag = 0

    '1890: .txtMetaData_07_LoopEnd.Text = ""
    '1900: .txtMetaData_07_LoopEnd.Tag = 0

    '1910: .txtMetaData_07_HookStart.Text = ""
    '1920: .txtMetaData_07_HookStart.Tag = 0

    '1930: .txtMetaData_07_HookEnd.Text = ""
    '1940: .txtMetaData_07_HookEnd.Tag = 0

    '1950: .txtMetaData_07_EndCue.Text = ""
    '1960: .txtMetaData_07_EndCue.Tag = 0

    '1970: .txtMetaData_07_TotalLength.Text = ""
    '1980: .txtMetaData_07_TotalLength.Tag = 0

    '1990: .txtMetaData_07_Volume.Text = ""
    '2000: .txtMetaData_07_Volume.Tag = 0

    '2010: .chkMetaData_07_SongIsVisible.CheckState = System.Windows.Forms.CheckState.Unchecked
    '2020: .chkMetaData_07_SongIsActing.CheckState = System.Windows.Forms.CheckState.Unchecked

    '2030: initDayFilterGrid("setMetaDataControlValues: clear")
    '2040: showSoundFilterCommand("")


    '2050: Case "edit"
    '					'.cboNewsFeedRadio.text = Trim(.lblNewsFeedRadio.Caption)
    '					'.cboNewsFeedGroup.text = Trim(.lblNewsFeedGroup.Caption)
    '					'.cboNewsFeedCategory.text = Trim(.lblNewsFeedCategory.Caption)
    '					'.cboNewsFeedSubCategory.text = Trim(.lblNewsFeedSubCategory.Caption)

    '2060: Case "show"
    '					'.lblNewsFeedRadio.Caption = " " & .cboNewsFeedRadio.text
    '					'.lblNewsFeedGroup.Caption = " " & .cboNewsFeedGroup.text
    '					'.lblNewsFeedCategory.Caption = " " & .cboNewsFeedCategory.text
    '					'.lblNewsFeedSubCategory.Caption = " " & .cboNewsFeedSubCategory.text
    '2070: End Select
    '2080: End With

    '2090: Exit Sub
    'ErrorHandler: 
    '2100: Call ErrorLogWrite("ERR", "setMetaDataControlValues: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub setMetaDataControlDefaultValuesByFlag()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData
    '			.chkMetaData_07_SongIsVisible.CheckState = System.Windows.Forms.CheckState.Checked
    '			.chkMetaData_07_SongIsActing.CheckState = System.Windows.Forms.CheckState.Checked
    '			.chkMetaData_07_JingleIsActing.CheckState = System.Windows.Forms.CheckState.Checked

    '			.optClassification(0).Checked = True
    '			.optMttv(0).Checked = True
    '			.optMttvCLX(0).Checked = True

    '			SelectItemDataInDBCombo(.cbo_00_Ages, 1)
    '			SelectItemDataInDBCombo(.cbo_00_Ages_CLX, 1)

    '			.txtMetaData_00_Year.Text = CStr(Year(Now))
    '			.txtMetaData_00_Month.Text = CStr(Month(Now))

    '			Select Case metaDataFlagIs
    '				Case "D"
    '					.optOrigin(0).Checked = True
    '					.optOwnProduction(0).Checked = True
    '				Case "S"
    '					.optOrigin(1).Checked = True
    '					.optOwnProduction(1).Checked = True
    '				Case "V", "R"
    '					.optOrigin(1).Checked = True
    '					.optOwnProduction(1).Checked = True

    '				Case "C"
    '					.optOwnProductionCLX(1).Checked = True

    '			End Select

    '			Select Case metaDataFlagIs
    '				Case "D", "S", "C", "R"


    '					.dtpMetaData_00_FirstDay.value = FormatDateTime(Today, DateFormat.ShortDate)
    '					.dtpMetaData_00_LastDay.value = FormatDateTime(CDate(UnixToNormal(1893448800)), DateFormat.ShortDate) '"2030.01.01"
    '					.dtpMetaData_00_DayOfDeletion.value = FormatDateTime(CDate(UnixToNormal(1893448800)), DateFormat.ShortDate) '"2030.01.01"

    '					.dtpMetaData_03_ValidityDate.value = FormatDateTime(CDate(UnixToNormal(1893448800)), DateFormat.ShortDate) '"2030.01.01"
    '					.dtpMetaData_03_CopyrightExpirationDate.value = FormatDateTime(CDate(UnixToNormal(1893448800)), DateFormat.ShortDate) '"2030.01.01"

    '				Case "V"
    '					.dtpMetaData_00_FirstDay.value = FormatDateTime(Today, DateFormat.ShortDate)
    '					.dtpMetaData_00_LastDay.value = FormatDateTime(System.Date.FromOADate(Today.ToOADate + 14), DateFormat.ShortDate)
    '					.dtpMetaData_00_DayOfDeletion.value = FormatDateTime(System.Date.FromOADate(Today.ToOADate + 21), DateFormat.ShortDate)

    '					.dtpMetaData_03_ValidityDate.value = FormatDateTime(System.Date.FromOADate(Today.ToOADate + 21), DateFormat.ShortDate)
    '					.dtpMetaData_03_CopyrightExpirationDate.value = FormatDateTime(System.Date.FromOADate(Today.ToOADate + 21), DateFormat.ShortDate)

    '			End Select

    '			'UPGRADE_WARNING: Couldn't resolve default property of object frm42MetaData.dtpMetaData_00_FirstDay.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.dtpMetaData_04_OnAirFirstDate.value = .dtpMetaData_00_FirstDay.value
    '			'UPGRADE_WARNING: Couldn't resolve default property of object frm42MetaData.dtpMetaData_00_LastDay.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.dtpMetaData_04_OnAirLastDate.value = .dtpMetaData_00_LastDay.value
    '			'UPGRADE_WARNING: Couldn't resolve default property of object frm42MetaData.dtpMetaData_00_LastDay.value. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.dtpMetaData_04_OnAirFurtherDate.value = .dtpMetaData_00_LastDay.value

    '			.txtMetaData_04_OnAirFirstTime.Text = "00:00:00"
    '			.txtMetaData_04_OnAirLastTime.Text = "23:59:59"
    '			.txtMetaData_04_OnAirFurtherTime.Text = "23:59:59"

    '			If metaDataRadioOwnerIsMain > 0 Then
    '				SelectItemDataInDBCombo(.cboMetaData_04_OnAirFirstRadio, metaDataRadioOwnerIsMain)
    '				SelectItemDataInDBCombo(.cboMetaData_04_OnAirLastRadio, metaDataRadioOwnerIsMain)
    '				SelectItemDataInDBCombo(.cboMetaData_04_OnAirFurtherRadio, metaDataRadioOwnerIsMain)
    '			Else
    '				SelectItemDataInDBCombo(.cboMetaData_04_OnAirFirstRadio, 1)
    '				SelectItemDataInDBCombo(.cboMetaData_04_OnAirLastRadio, 1)
    '				SelectItemDataInDBCombo(.cboMetaData_04_OnAirFurtherRadio, 1)
    '			End If

    '			' display dates
    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_00_FirstDay.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_00_FirstDay.Text = FormatDateTime(.dtpMetaData_00_FirstDay.value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_00_FirstDay.value)
    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_00_LastDay.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_00_LastDay.Text = FormatDateTime(.dtpMetaData_00_LastDay.value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_00_LastDay.value)
    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_00_DayOfDeletion.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_00_DayOfDeletion.Text = FormatDateTime(.dtpMetaData_00_DayOfDeletion.value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_00_DayOfDeletion.value)

    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_04_OnAirFirstDate.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_04_OnAirFirstDate.Text = FormatDateTime(.dtpMetaData_04_OnAirFirstDate.value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_04_OnAirFirstDate.value)
    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_04_OnAirLastDate.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_04_OnAirLastDate.Text = FormatDateTime(.dtpMetaData_04_OnAirLastDate.value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_04_OnAirLastDate.value)
    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_04_OnAirFurtherDate.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_04_OnAirFurtherDate.Text = FormatDateTime(.dtpMetaData_04_OnAirFurtherDate.value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_04_OnAirFurtherDate.value)


    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_03_ValidityDate.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_03_ValidityDate.Text = FormatDateTime(.dtpMetaData_03_ValidityDate._Value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_03_ValidityDate.value)
    '			'UPGRADE_WARNING: Couldn't resolve default property of object GetDay(frm42MetaData.dtpMetaData_03_CopyrightExpirationDate.value). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			.asxMetaData_03_CopyrightExpirationDate.Text = FormatDateTime(.dtpMetaData_03_CopyrightExpirationDate._Value, DateFormat.ShortDate) & " " & GetDay(.dtpMetaData_03_CopyrightExpirationDate.value)

    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataControlDefaultValuesByFlag: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub setMetaDataLayout_Form()
    '10: On Error GoTo ErrorHandler

    '		Dim formWidth As Single
    '		Dim formHeight As Single
    '		Dim formHalf As Single
    '		Dim labelWidth As Single
    '		Dim rightComponentsLeft_Label As Single
    '		Dim rightComponentsLeft_TextBox As Single
    '		Dim componentsWidth_Max As Single
    '		Dim componentsWidth_Max_Rtf As Single
    '		Dim componentsWidth_Max_DataCombo As Single
    '		Dim componentsWidth_Max_AddNew As Single
    '		Dim leftButtonsLeft As Single
    '		Dim leftButtonsLeftModified1 As Single
    '		Dim leftButtonsLeftModified1_OK As Single
    '		Dim leftButtonsLeftModified2 As Single
    '		Dim leftButtonsLeftModified2_OK As Single
    '		Dim rightButtonsLeft As Single
    '		Dim leftButtonsLeft_OK As Single
    '		Dim rightButtonsLeft_OK As Single

    '20: With frm42MetaData
    '30: .asxButtons.Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.pctMenu.Height) - VB6.PixelsToTwipsY(.asxButtons.Height))
    '40: formWidth = VB6.PixelsToTwipsX(.Width) - VB6.PixelsToTwipsX(.pctMenu.Width)
    '50: formHeight = VB6.PixelsToTwipsY(.Height) - (VB6.PixelsToTwipsY(.pctTop.Height) + defCaptionHeight)
    '60: formHalf = (formWidth / 2) - 140
    '70: labelWidth = 1815
    '80: rightComponentsLeft_Label = formHalf + 100
    '90: rightComponentsLeft_TextBox = rightComponentsLeft_Label + labelWidth + 100
    '100: componentsWidth_Max = formHalf - (VB6.PixelsToTwipsX(.txtMetaData_00_Title(0).Left) + 100)
    '110: componentsWidth_Max_Rtf = componentsWidth_Max - 200
    '120: componentsWidth_Max_DataCombo = componentsWidth_Max - 360
    '130: componentsWidth_Max_AddNew = componentsWidth_Max_DataCombo - 360
    '140: leftButtonsLeft = VB6.PixelsToTwipsX(.txtMetaData_00_Title(0).Left) + (componentsWidth_Max - 360)
    '150: rightButtonsLeft = rightComponentsLeft_TextBox + (componentsWidth_Max - 360)
    '160: leftButtonsLeft_OK = leftButtonsLeft - 360
    '170: rightButtonsLeft_OK = rightButtonsLeft - 360

    '180: leftButtonsLeftModified1 = leftButtonsLeft + 120
    '190: leftButtonsLeftModified1_OK = leftButtonsLeftModified1 - 360
    '200: leftButtonsLeftModified2 = leftButtonsLeft + 350
    '210: leftButtonsLeftModified2_OK = leftButtonsLeftModified2 - 360


    '			' header
    '220: .lblMetaDataTitle.Width = VB6.TwipsToPixelsX(componentsWidth_Max + 1000)
    '230: .lblMetaDataCreatedUpdated(0).Width = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaDataTitle.Width) - 800)
    '240: .lblMetaDataCreatedUpdated(1).Width = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaDataTitle.Width) - 800)

    '250: .lblMetaDataHeader_Label(4).Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label + VB6.PixelsToTwipsX(.pctMenu.Width))
    '260: .lblMetaDataHeader_Label(5).Left = .lblMetaDataHeader_Label(4).Left

    '270: .lblMetaDataCreatedUpdated(0).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaDataHeader_Label(4).Left) + VB6.PixelsToTwipsX(.lblMetaDataHeader_Label(4).Width) + 80)
    '280: .lblMetaDataCreatedUpdated(1).Left = .lblMetaDataCreatedUpdated(0).Left

    '290: .lblMetaData_00_Status.Left = VB6.TwipsToPixelsX((VB6.PixelsToTwipsX(.lblMetaDataTitle.Left) + VB6.PixelsToTwipsX(.lblMetaDataTitle.Width)) - VB6.PixelsToTwipsX(.lblMetaData_00_Status.Width))
    '300: .lblMetaDataHeader_Label(3).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaData_00_Status.Left) - (VB6.PixelsToTwipsX(.lblMetaDataHeader_Label(3).Width) + 40))
    '310: .lblMetaDataType.Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaDataHeader_Label(3).Left) - (VB6.PixelsToTwipsX(.lblMetaDataType.Width) + 100))
    '320: .lblMetaDataHeader_Label(2).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaDataType.Left) - (VB6.PixelsToTwipsX(.lblMetaDataHeader_Label(2).Width) + 40))

    '			' 00_basic
    '330: If .pctForm(0).Visible = True Then Call setMetaDataLayout_00(0, formWidth, formHeight, formHalf, componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, rightComponentsLeft_Label, rightComponentsLeft_TextBox, leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)

    '			' 01_contents
    '340: If .pctForm(1).Visible = True Then Call setMetaDataLayout_01(1, formWidth, formHeight, formHalf, componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, rightComponentsLeft_Label, rightComponentsLeft_TextBox, leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)

    '			' 02_msm
    '350: If .pctForm(2).Visible = True Then Call setMetaDataLayout_02(2, formWidth, formHeight, formHalf, componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, rightComponentsLeft_Label, rightComponentsLeft_TextBox, leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)

    '			' 03_production
    '360: If .pctForm(3).Visible = True Then Call setMetaDataLayout_03(3, formWidth, formHeight, formHalf, componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, rightComponentsLeft_Label, rightComponentsLeft_TextBox, leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)

    '			' 04_ontheair
    '370: If .pctForm(4).Visible = True Then
    '380: .pctForm(4).Width = VB6.TwipsToPixelsX(formWidth)
    '390: .pctForm(4).Height = VB6.TwipsToPixelsY(formHeight)
    '400: End If

    '			' 05_contact
    '410: If .pctForm(5).Visible = True Then Call setMetaDataLayout_05(5, formWidth, formHeight, formHalf, componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, rightComponentsLeft_Label, rightComponentsLeft_TextBox, leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)

    '			' 06_remark
    '420: If .pctForm(6).Visible = True Then
    '430: .pctForm(6).Width = VB6.TwipsToPixelsX(formWidth)
    '440: .pctForm(6).Height = VB6.TwipsToPixelsY(formHeight)
    '450: End If

    '			' 07_songs
    '460: If .pctForm(7).Visible = True Then Call setMetaDataLayout_07(7, formWidth, formHeight, formHalf, componentsWidth_Max, componentsWidth_Max_Rtf, componentsWidth_Max_DataCombo, componentsWidth_Max_AddNew, rightComponentsLeft_Label, rightComponentsLeft_TextBox, leftButtonsLeft, rightButtonsLeft, leftButtonsLeft_OK, rightButtonsLeft_OK, leftButtonsLeftModified1, leftButtonsLeftModified1_OK, leftButtonsLeftModified2, leftButtonsLeftModified2_OK)


    '			' 08_grouping
    '470: With .pctForm(8)
    '480: If .Visible = True Then
    '490: .Width = VB6.TwipsToPixelsX(formWidth)
    '500: .Height = VB6.TwipsToPixelsY(formHeight)
    '510: End If
    '520: End With


    '			' 09_cue editor
    '530: With .pctForm(9)
    '540: If .Visible = True Then
    '550: .Width = VB6.TwipsToPixelsX(formWidth)
    '560: .Height = VB6.TwipsToPixelsY(formHeight / 2)
    '570: .Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(frm42MetaData.Height) - (VB6.PixelsToTwipsY(.Height) + 400))
    '580: End If
    '590: End With

    '			' categorization
    '600: With .pctForm(11)
    '610: If .Visible = True Then
    '620: .Width = VB6.TwipsToPixelsX(formWidth)
    '630: .Height = VB6.TwipsToPixelsY(formHeight)
    '650: End If
    '660: End With

    '670: With .VScroll1
    '680: .Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(frm42MetaData.Width) - (VB6.PixelsToTwipsX(.Width) + 120))
    '690: .Top = frm42MetaData.pctTop.Height
    '700: .Height = VB6.TwipsToPixelsY(formHeight - VB6.PixelsToTwipsY(frm42MetaData.pctForm(9).Height))
    '710: End With

    '720: End With

    'ExitFromSub: 
    '730: Exit Sub
    'ErrorHandler: 
    '740: Call ErrorLogWrite("ERR", "setMetaDataLayout_Form: " & Err.Number & "  " & Err.Description & " " & Erl())
    '750: Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataLayout_00(ByVal Index As Short, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, ByVal componentsWidth_Max As Single, ByVal componentsWidth_Max_Rtf As Single, ByVal componentsWidth_Max_DataCombo As Single, ByVal componentsWidth_Max_AddNew As Single, ByVal rightComponentsLeft_Label As Single, ByVal rightComponentsLeft_TextBox As Single, ByVal leftButtonsLeft As Single, ByVal rightButtonsLeft As Single, ByVal leftButtonsLeft_OK As Single, ByVal rightButtonsLeft_OK As Single, ByVal leftButtonsLeftModified1 As Single, ByVal leftButtonsLeftModified1_OK As Single, ByVal leftButtonsLeftModified2 As Single, ByVal leftButtonsLeftModified2_OK As Single)
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		With frm42MetaData
    '			' 00_basic left side
    '			.pctForm(Index).Width = VB6.TwipsToPixelsX(formWidth)
    '			.pctForm(Index).Height = VB6.TwipsToPixelsY(formHeight)

    '			.txtMetaData_00_Title(0).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_00_Title(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_00_Title(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_00_Title(3).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_00_Title(4).Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.fraMetaDataOptionButtons(0).Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			'.txtMetaData_00_TitleType.Width = componentsWidth_Max
    '			'.cboMetaData_00_TitleType.Width = componentsWidth_Max_DataCombo

    '			.txtMetaData_00_OpusNr.Width = VB6.TwipsToPixelsX((VB6.PixelsToTwipsX(.txtMetaData_00_Title(0).Left) + VB6.PixelsToTwipsX(.txtMetaData_00_Title(0).Width)) - VB6.PixelsToTwipsX(.txtMetaData_00_OpusNr.Left))

    '			.cboMetaData_07_OwnerRadio.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_07_MainGroup.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_07_MainGroup.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.cboMetaData_00_Genre.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_00_Genre.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.cboMetaData_07_Style.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)
    '			.txtMetaData_07_Style.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.btnAddNewMetaData_07_Style.Left = VB6.TwipsToPixelsX((VB6.PixelsToTwipsX(.cboMetaData_07_Style.Left) + VB6.PixelsToTwipsX(.cboMetaData_07_Style.Width)) + 10)
    '			.btnAddNewMetaData_07_Style.BringToFront()

    '			.cboMetaData_00_Language.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)
    '			.txtMetaData_00_Language.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.btnAddNewMetaData_00_Language.Left = VB6.TwipsToPixelsX((VB6.PixelsToTwipsX(.cboMetaData_00_Language.Left) + VB6.PixelsToTwipsX(.cboMetaData_00_Language.Width)) + 10)
    '			.btnAddNewMetaData_00_Language.BringToFront()

    '			.cbo_00_Ages.Width = VB6.TwipsToPixelsX((VB6.PixelsToTwipsX(.txtMetaData_00_Title(0).Left) + VB6.PixelsToTwipsX(.txtMetaData_00_Title(0).Width)) - VB6.PixelsToTwipsX(.cbo_00_Ages.Left))
    '			.cboMetaData_00_PublicService.Width = .cbo_00_Ages.Width
    '			.cbo_00_ProgramType.Width = .cbo_00_Ages.Width

    '			'.fraSoundFileOptions.Width = .txtMetaData_00_Title(4).Left + (.txtMetaData_00_Title(4).Width - 100)





    '			' right
    '			.txtMetaData_00_Performer(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Performer(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_Performer(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max - (VB6.PixelsToTwipsX(.cboCollab(0).Width) + 40))
    '			.cboMetaData_00_Performer(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo - (VB6.PixelsToTwipsX(.cboCollab(0).Width) + 40))

    '			.txtMetaData_00_Performer(3).Width = .txtMetaData_00_Performer(2).Width
    '			.cboMetaData_00_Performer(3).Width = .cboMetaData_00_Performer(2).Width

    '			.txtMetaData_00_AdditionalPerformers.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)




    '			.txtMetaData_00_Album.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Album.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_Publisher.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Publisher.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_Author(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Author(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_Author(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Author(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_Author(3).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Author(3).Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_AdditionalAuthors.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_00_AuthorRole.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' right left
    '			For i = .lblMetaData_00_Right.LBound To .lblMetaData_00_Right.UBound
    '				.lblMetaData_00_Right(i).Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label)
    '			Next i

    '			.txtMetaData_00_Performer(1).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_00_Performer(1).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboCollab(0).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboCollab(1).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_00_Performer(2).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.cboCollab(0).Left) + VB6.PixelsToTwipsX(.cboCollab(0).Width) + 40)
    '			.txtMetaData_00_Performer(3).Left = .txtMetaData_00_Performer(2).Left
    '			.cboMetaData_00_Performer(2).Left = .txtMetaData_00_Performer(2).Left
    '			.cboMetaData_00_Performer(3).Left = .txtMetaData_00_Performer(2).Left

    '			.cboMetaData_00_Role.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_00_AdditionalPerformers.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)



    '			.txtMetaData_00_Album.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_00_Album.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			' track nr
    '			.txtMetaData_00_TrackNr.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.lblMetaData_00_Middle(0).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.txtMetaData_00_TrackNr.Left) + VB6.PixelsToTwipsX(.txtMetaData_00_TrackNr.Width) + 80)

    '			' year, month
    '			.txtMetaData_00_Year.Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.lblMetaData_00_Middle(0).Left) + VB6.PixelsToTwipsX(.lblMetaData_00_Middle(0).Width) + 80)
    '			.txtMetaData_00_Month.Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.txtMetaData_00_Year.Left) + VB6.PixelsToTwipsX(.txtMetaData_00_Year.Width) + 80)


    '			.txtMetaData_00_Publisher.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_00_Publisher.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)


    '			.txtMetaData_00_Author(1).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_00_Author(1).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_00_Author(2).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_00_Author(2).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_00_Author(3).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_00_Author(3).Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_00_AdditionalAuthors.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_00_AuthorRole.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)




    '			.txtMetaData_00_Format.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.txtMetaData_00_Path.Width = VB6.TwipsToPixelsX(componentsWidth_Max - 1100)
    '			.btnListenSound.Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.txtMetaData_00_Path.Left) + VB6.PixelsToTwipsX(.txtMetaData_00_Path.Width) + 80)
    '			.btnExportSound.Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.btnListenSound.Left) + VB6.PixelsToTwipsX(.btnListenSound.Width) + 80)

    '			.txtMetaData_00_FileLength.Width = VB6.TwipsToPixelsX(componentsWidth_Max - 3120)


    '			.asxMetaData_00_FirstDay.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.asxMetaData_00_LastDay.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.asxMetaData_00_DayOfDeletion.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.dtpMetaData_00_FirstDay.Left = VB6.TwipsToPixelsX((VB6.PixelsToTwipsX(.asxMetaData_00_FirstDay.Left) + VB6.PixelsToTwipsX(.asxMetaData_00_FirstDay.Width)) + 10)
    '			.dtpMetaData_00_LastDay.Left = .dtpMetaData_00_FirstDay.Left
    '			.dtpMetaData_00_DayOfDeletion.Left = .dtpMetaData_00_FirstDay.Left

    '			' addnew
    '			'.btnAddNewMetaData_00_TitleType.Left = leftButtonsLeft


    '			.btnAddNewMetaData_00_Performer(1).Left = VB6.TwipsToPixelsX(rightButtonsLeft)
    '			.btnAddNewMetaData_00_Performer(2).Left = VB6.TwipsToPixelsX(rightButtonsLeft)
    '			.btnAddNewMetaData_00_Performer(3).Left = VB6.TwipsToPixelsX(rightButtonsLeft)

    '			.btnAddNewMetaData_00_AdditionalPerformers.Left = VB6.TwipsToPixelsX(rightButtonsLeft)


    '			.btnAddNewMetaData_00_Album.Left = VB6.TwipsToPixelsX(rightButtonsLeft)
    '			.btnAddNewMetaData_00_Publisher.Left = VB6.TwipsToPixelsX(rightButtonsLeft)

    '			.btnAddNewMetaData_00_Author(1).Left = VB6.TwipsToPixelsX(rightButtonsLeft)
    '			.btnAddNewMetaData_00_Author(2).Left = VB6.TwipsToPixelsX(rightButtonsLeft)
    '			.btnAddNewMetaData_00_Author(3).Left = VB6.TwipsToPixelsX(rightButtonsLeft)

    '			Select Case .txtAddNewMetaData_00.Tag
    '				Case "07_Style", "00_Language"
    '					.btnAddNewMetaData_00_OKCancel(0).Left = VB6.TwipsToPixelsX(leftButtonsLeft_OK)
    '					.btnAddNewMetaData_00_OKCancel(1).Left = VB6.TwipsToPixelsX(leftButtonsLeft)
    '					'                .txtAddNewMetaData_00.Width = componentsWidth_Max_AddNew

    '				Case Else
    '					.btnAddNewMetaData_00_OKCancel(0).Left = VB6.TwipsToPixelsX(rightButtonsLeft_OK)
    '					.btnAddNewMetaData_00_OKCancel(1).Left = VB6.TwipsToPixelsX(rightButtonsLeft)

    '					Select Case .txtAddNewMetaData_00.Tag
    '						Case "00_Performer2", "00_Performer3"
    '							.txtAddNewMetaData_00.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew - (VB6.PixelsToTwipsX(.cboCollab(0).Width) + 40))
    '						Case Else
    '							.txtAddNewMetaData_00.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew)
    '					End Select
    '			End Select


    '			'.asxMetaData_00_FirstDay.Left = rightComponentsLeft_TextBox
    '			'.asxMetaData_00_LastDay.Left = rightComponentsLeft_TextBox


    '			'.dtpMetaData_00_FirstDay.Left = rightComponentsLeft_TextBox + .asxMetaData_00_FirstDay.Width + 10
    '			'.dtpMetaData_00_LastDay.Left = .dtpMetaData_00_FirstDay.Left


    '			'.lblMetaData_00_DayOfDeletion.Left = .dtpMetaData_00_FirstDay.Left + .dtpMetaData_00_FirstDay.Width + 40
    '			'.asxMetaData_00_DayOfDeletion.Left = .lblMetaData_00_DayOfDeletion.Left
    '			'.dtpMetaData_00_DayOfDeletion.Left = .asxMetaData_00_DayOfDeletion.Left + .asxMetaData_00_DayOfDeletion.Width + 10

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_00: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataLayout_01(ByVal Index As Short, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, ByVal componentsWidth_Max As Single, ByVal componentsWidth_Max_Rtf As Single, ByVal componentsWidth_Max_DataCombo As Single, ByVal componentsWidth_Max_AddNew As Single, ByVal rightComponentsLeft_Label As Single, ByVal rightComponentsLeft_TextBox As Single, ByVal leftButtonsLeft As Single, ByVal rightButtonsLeft As Single, ByVal leftButtonsLeft_OK As Single, ByVal rightButtonsLeft_OK As Single, ByVal leftButtonsLeftModified1 As Single, ByVal leftButtonsLeftModified1_OK As Single, ByVal leftButtonsLeftModified2 As Single, ByVal leftButtonsLeftModified2_OK As Single)
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		With frm42MetaData

    '			' 01_contents left
    '			.pctForm(Index).Width = VB6.TwipsToPixelsX(formWidth)
    '			.pctForm(Index).Height = VB6.TwipsToPixelsY(formHeight)

    '			.shaMetaData_01_Text.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.rtfMetaData_01_Text.Width = VB6.TwipsToPixelsX(componentsWidth_Max_Rtf)

    '			If metaDataFlagIs <> "D" And metaDataFlagIs <> "V" Then
    '				.shaMetaData_01_Text.Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.Height) - 3400)
    '				.rtfMetaData_01_Text.Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.shaMetaData_01_Text.Height) - 200)
    '			Else
    '				.shaMetaData_01_Text.Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.Height) - (3400 + 1000))
    '				.rtfMetaData_01_Text.Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.shaMetaData_01_Text.Height) - (200 + 1000))

    '				.lblMetaData_01_Left(1).Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.shaMetaData_01_Text.Top) + VB6.PixelsToTwipsY(.shaMetaData_01_Text.Height) + 200)
    '				.lblMetaData_01_Left(2).Top = .lblMetaData_01_Left(1).top
    '				.lblMetaData_01_Left(3).Top = .lblMetaData_01_Left(1).top

    '				.pctPicture(0).Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.lblMetaData_01_Left(2).Top) + VB6.PixelsToTwipsY(.lblMetaData_01_Left(2).Height) + 20)
    '				.pctPicture(1).Top = .pctPicture(0).top

    '				.cmdPicture(0).Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.pctPicture(0).Top) + VB6.PixelsToTwipsY(.pctPicture(0).Height) - VB6.PixelsToTwipsY(.cmdPicture(0).Height))
    '				.cmdPicture(1).Top = .cmdPicture(0).top
    '			End If


    '			' 01_contents right
    '			' left
    '			For i = .lblMetaData_01_Right.LBound To .lblMetaData_01_Right.UBound
    '				.lblMetaData_01_Right(i).Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label)
    '			Next i


    '			.txtMetaData_01_Genre.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_01_Genre.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_01_KeyWords.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_01_ShortInfo.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.shaMetaData_01_Description.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.rtfMetaData_01_Description.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox + 100)




    '			' width
    '			.txtMetaData_01_Genre.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_01_Genre.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_01_KeyWords.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.txtMetaData_01_ShortInfo.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.shaMetaData_01_Description.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.rtfMetaData_01_Description.Width = VB6.TwipsToPixelsX(componentsWidth_Max_Rtf)
    '			.shaMetaData_01_Description.Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.shaMetaData_01_Text.Height) - 1940)
    '			.rtfMetaData_01_Description.Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.shaMetaData_01_Description.Height) - 200)





    '			' addnew
    '			.btnAddNewMetaData_01_Genre.Left = VB6.TwipsToPixelsX(rightButtonsLeft)

    '			' common
    '			.btnAddNewMetaData_01_OKCancel(0).Left = VB6.TwipsToPixelsX(leftButtonsLeft_OK)
    '			.btnAddNewMetaData_01_OKCancel(1).Left = VB6.TwipsToPixelsX(leftButtonsLeft)
    '			.txtAddNewMetaData_01.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew)

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_01: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataLayout_02(ByVal Index As Short, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, ByVal componentsWidth_Max As Single, ByVal componentsWidth_Max_Rtf As Single, ByVal componentsWidth_Max_DataCombo As Single, ByVal componentsWidth_Max_AddNew As Single, ByVal rightComponentsLeft_Label As Single, ByVal rightComponentsLeft_TextBox As Single, ByVal leftButtonsLeft As Single, ByVal rightButtonsLeft As Single, ByVal leftButtonsLeft_OK As Single, ByVal rightButtonsLeft_OK As Single, ByVal leftButtonsLeftModified1 As Single, ByVal leftButtonsLeftModified1_OK As Single, ByVal leftButtonsLeftModified2 As Single, ByVal leftButtonsLeftModified2_OK As Single)
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData
    '			' 02_msm left
    '			.pctForm(Index).Width = VB6.TwipsToPixelsX(formWidth)
    '			.pctForm(Index).Height = VB6.TwipsToPixelsY(formHeight)

    '			.txtMetaData_02_Contributor.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_02_Contributor.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.shaMetaData_02_ContributorData.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.rtfMetaData_02_ContributorData.Width = VB6.TwipsToPixelsX(componentsWidth_Max_Rtf)
    '			.txtMetaData_02_ContributorRole.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' 02_msm right
    '			' left
    '			.lblMetaData_02_Right(0).Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label)
    '			.shaMetaData_02_Cast.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.rtfMetaData_02_Cast.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox + 100)

    '			.shaMetaData_02_Cast.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.rtfMetaData_02_Cast.Width = VB6.TwipsToPixelsX(componentsWidth_Max_Rtf)


    '			.txtMetaData_00_Editor(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Editor(1).Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.txtMetaData_00_Editor(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_00_Editor(2).Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			'addnew
    '			.btnAddNewMetaData_02_Contributor.Left = VB6.TwipsToPixelsX(leftButtonsLeft)




    '			' common
    '			.btnAddNewMetaData_02_OKCancel(0).Left = VB6.TwipsToPixelsX(leftButtonsLeft_OK)
    '			.btnAddNewMetaData_02_OKCancel(1).Left = VB6.TwipsToPixelsX(leftButtonsLeft)
    '			.txtAddNewMetaData_02.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew)

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_02: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataLayout_03(ByVal Index As Short, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, ByVal componentsWidth_Max As Single, ByVal componentsWidth_Max_Rtf As Single, ByVal componentsWidth_Max_DataCombo As Single, ByVal componentsWidth_Max_AddNew As Single, ByVal rightComponentsLeft_Label As Single, ByVal rightComponentsLeft_TextBox As Single, ByVal leftButtonsLeft As Single, ByVal rightButtonsLeft As Single, ByVal leftButtonsLeft_OK As Single, ByVal rightButtonsLeft_OK As Single, ByVal leftButtonsLeftModified1 As Single, ByVal leftButtonsLeftModified1_OK As Single, ByVal leftButtonsLeftModified2 As Single, ByVal leftButtonsLeftModified2_OK As Single)
    '		On Error GoTo ErrorHandler

    '		Dim i As Short

    '		With frm42MetaData
    '			' 03_production left
    '			.pctForm(Index).Width = VB6.TwipsToPixelsX(formWidth)
    '			.pctForm(Index).Height = VB6.TwipsToPixelsY(formHeight)

    '			' record
    '			.asxMetaData_03_RecordDate.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_RecordComputer.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_RecordMode.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_RecorderUser.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' record modify
    '			.asxMetaData_03_RecordModifyDate.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_RecordModifyComputer.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_RecordModifyMode.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_RecordModifyUser.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' source
    '			.txtMetaData_03_Source.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_03_Source.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_03_SourceHolder.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_03_SourceHolder.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_03_Quality.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_03_Quality.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			' mfn
    '			.txtMetaData_03_MFNID.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' archive
    '			.txtMetaData_03_ArchiveRecorder.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_03_ArchiveRecorder.Width = VB6.TwipsToPixelsX(componentsWidth_Max)


    '			' 03_production right
    '			' data creation
    '			For i = .lblMetaData_03_Right.LBound To .lblMetaData_03_Right.UBound
    '				.lblMetaData_03_Right(i).Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label)
    '			Next i

    '			.asxMetaData_03_DataCreationDate.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_03_DataCreationComputer.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_03_DataCreationMode.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_03_DataCreationUser.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.asxMetaData_03_DataCreationDate.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_DataCreationComputer.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_DataCreationMode.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_DataCreationUser.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' data modify
    '			.asxMetaData_03_DataModifyDate.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_03_DataModifyComputer.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_03_DataModifyMode.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.txtMetaData_03_DataModifyUser.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.asxMetaData_03_DataModifyDate.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_DataModifyComputer.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_DataModifyMode.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.txtMetaData_03_DataModifyUser.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' reviewer
    '			.txtMetaData_03_Reviewer.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.cboMetaData_03_Reviewer.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)

    '			.txtMetaData_03_Reviewer.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_03_Reviewer.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			' validity
    '			.asxMetaData_03_ValidityDate.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)
    '			.asxMetaData_03_CopyrightExpirationDate.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox)


    '			.dtpMetaData_03_ValidityDate.Left = VB6.TwipsToPixelsX(rightComponentsLeft_TextBox + VB6.PixelsToTwipsX(.asxMetaData_03_ValidityDate.Width) + 10)
    '			.dtpMetaData_03_CopyrightExpirationDate.Left = .dtpMetaData_03_ValidityDate.Left

    '			' addnew
    '			.btnAddNewMetaData_03_Source.Left = VB6.TwipsToPixelsX(leftButtonsLeft)

    '			.btnAddNewMetaData_03_SourceHolder.Left = VB6.TwipsToPixelsX(leftButtonsLeft)

    '			.btnAddNewMetaData_03_Quality.Left = VB6.TwipsToPixelsX(leftButtonsLeft)

    '			' common
    '			.btnAddNewMetaData_03_OKCancel(0).Left = VB6.TwipsToPixelsX(leftButtonsLeft_OK)
    '			.btnAddNewMetaData_03_OKCancel(1).Left = VB6.TwipsToPixelsX(leftButtonsLeft)
    '			.txtAddNewMetaData_03.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew)


    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_03: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataLayout_05(ByVal Index As Short, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, ByVal componentsWidth_Max As Single, ByVal componentsWidth_Max_Rtf As Single, ByVal componentsWidth_Max_DataCombo As Single, ByVal componentsWidth_Max_AddNew As Single, ByVal rightComponentsLeft_Label As Single, ByVal rightComponentsLeft_TextBox As Single, ByVal leftButtonsLeft As Single, ByVal rightButtonsLeft As Single, ByVal leftButtonsLeft_OK As Single, ByVal rightButtonsLeft_OK As Single, ByVal leftButtonsLeftModified1 As Single, ByVal leftButtonsLeftModified1_OK As Single, ByVal leftButtonsLeftModified2 As Single, ByVal leftButtonsLeftModified2_OK As Single)
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData
    '			'05_contact
    '			.pctForm(Index).Width = VB6.TwipsToPixelsX(formWidth)
    '			.pctForm(Index).Height = VB6.TwipsToPixelsY(formHeight)

    '			.txtMetaData_05_ContactType.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_05_ContactType.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_05_OriginPlace.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_05_OriginPlace.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_05_OriginTime.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_05_OriginTime.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_05_Rights.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_05_Rights.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_05_PermissionInternal.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_05_PermissionInternal.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.txtMetaData_05_PermissionExternal.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_05_PermissionExternal.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			' addnew
    '			.btnAddNewMetaData_05_ContactType.Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)

    '			.btnAddNewMetaData_05_OriginPlace.Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)

    '			.btnAddNewMetaData_05_OriginTime.Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)

    '			.btnAddNewMetaData_05_Rights.Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)

    '			.btnAddNewMetaData_05_PermissionInternal.Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)

    '			.btnAddNewMetaData_05_PermissionExternal.Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)


    '			' common
    '			.btnAddNewMetaData_05_OKCancel(0).Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2_OK)
    '			.btnAddNewMetaData_05_OKCancel(1).Left = VB6.TwipsToPixelsX(leftButtonsLeftModified2)
    '			.txtAddNewMetaData_05.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew)
    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_05: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub

    '	Private Sub setMetaDataLayout_07(ByVal Index As Short, ByVal formWidth As Single, ByVal formHeight As Single, ByVal formHalf As Single, ByVal componentsWidth_Max As Single, ByVal componentsWidth_Max_Rtf As Single, ByVal componentsWidth_Max_DataCombo As Single, ByVal componentsWidth_Max_AddNew As Single, ByVal rightComponentsLeft_Label As Single, ByVal rightComponentsLeft_TextBox As Single, ByVal leftButtonsLeft As Single, ByVal rightButtonsLeft As Single, ByVal leftButtonsLeft_OK As Single, ByVal rightButtonsLeft_OK As Single, ByVal leftButtonsLeftModified1 As Single, ByVal leftButtonsLeftModified1_OK As Single, ByVal leftButtonsLeftModified2 As Single, ByVal leftButtonsLeftModified2_OK As Single)
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData
    '			'07_songs
    '			.pctForm(Index).Width = VB6.TwipsToPixelsX(formWidth)
    '			.pctForm(Index).Height = VB6.TwipsToPixelsY(formHeight)

    '			.cboMetaData_07_OwnerRadio.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.txtMetaData_07_MainGroup.Width = VB6.TwipsToPixelsX(componentsWidth_Max)
    '			.cboMetaData_07_MainGroup.Width = VB6.TwipsToPixelsX(componentsWidth_Max)

    '			.txtMetaData_07_CLX_Title.Width = VB6.TwipsToPixelsX(7020)


    '			.txtMetaData_07_Tempo.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)
    '			.cboMetaData_07_Tempo.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo)

    '			.fraCategorySettings(0).Width = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.cboMetaData_07_Style.Left) + VB6.PixelsToTwipsX(.cboMetaData_07_Style.Width)) 'songs
    '			.fraCategorySettings(1).Width = .fraCategorySettings(0).Width ' jingles
    '			.fraCategorySettings(2).Width = VB6.TwipsToPixelsX(formWidth) ' clx
    '			'.fraCategorySettings(3).Width = .fraCategorySettings(0).Width   ' voices


    '			' clx
    '			.txtMetaData_07_CLX(0).Width = VB6.TwipsToPixelsX(5880)
    '			.txtMetaData_07_CLX(1).Width = .txtMetaData_07_CLX(0).Width
    '			'.txtMetaData_07_CLX(2) is underlay volume
    '			.txtMetaData_07_CLX(3).Width = .txtMetaData_07_CLX(0).Width
    '			.txtMetaData_07_CLX(4).Width = .txtMetaData_07_CLX(0).Width

    '			.btnMetaData_07_CLXListen(0).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.txtMetaData_07_CLX(0).Left) + VB6.PixelsToTwipsX(.txtMetaData_07_CLX(0).Width) + 40)
    '			.btnMetaData_07_CLXListen(1).Left = .btnMetaData_07_CLXListen(0).Left
    '			.btnMetaData_07_CLXListen(3).Left = .btnMetaData_07_CLXListen(0).Left
    '			.btnMetaData_07_CLXListen(4).Left = .btnMetaData_07_CLXListen(0).Left


    '			.btnMetaData_07_CLXDelete(0).Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.btnMetaData_07_CLXListen(0).Left) + VB6.PixelsToTwipsX(.btnMetaData_07_CLXListen(0).Width) + 40)
    '			.btnMetaData_07_CLXDelete(1).Left = .btnMetaData_07_CLXDelete(0).Left
    '			.btnMetaData_07_CLXDelete(3).Left = .btnMetaData_07_CLXDelete(0).Left
    '			.btnMetaData_07_CLXDelete(4).Left = .btnMetaData_07_CLXDelete(0).Left

    '			resizeJinglesForCLXFlex()

    '			.fraCuePoints.Width = .fraCategorySettings(0).Width

    '			.chkMetaData_07_SongIsVisible.Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label)

    '			.fraDayFilter.Left = VB6.TwipsToPixelsX(rightComponentsLeft_Label)

    '			' addnew
    '			'.btnAddNewMetaData_07_MainGroup.Left = leftButtonsLeft
    '			.btnAddNewMetaData_07_Style.Left = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(.fraCategorySettings(0).Left) + VB6.PixelsToTwipsX(.fraCategorySettings(0).Width))


    '			' common
    '			.btnAddNewMetaData_07_Tempo.Left = VB6.TwipsToPixelsX(leftButtonsLeft)
    '			.btnAddNewMetaData_07_Tempo.Top = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(.fraCategorySettings(0).Top) + VB6.PixelsToTwipsY(.txtMetaData_07_Tempo.Top))

    '			.btnAddNewMetaData_07_OKCancel(0).Left = VB6.TwipsToPixelsX(leftButtonsLeft_OK)
    '			.btnAddNewMetaData_07_OKCancel(1).Left = VB6.TwipsToPixelsX(leftButtonsLeft)
    '			.txtAddNewMetaData_07.Width = VB6.TwipsToPixelsX(componentsWidth_Max_AddNew)
    '			.txtAddNewMetaData_07_Songs.Width = VB6.TwipsToPixelsX(componentsWidth_Max_DataCombo) ' reduced by a width of button

    '		End With

    'ExitFromSub: 
    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataLayout_07: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		Resume ExitFromSub
    '	End Sub
End Module