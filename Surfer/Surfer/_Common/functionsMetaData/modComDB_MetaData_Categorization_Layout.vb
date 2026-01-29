Option Strict Off
Option Explicit On
Module modComDB_MetaData_Categorization_Layout
	
    '	Public heightPlaceGrouping As Single
    '	Public heightPlaceGroupingFifth As Single

    '	Public receiverIsRised As String
    '	Public toShowSongRestData As Boolean


    '	Public fontSizeWidthCoeff As Double

    '	Public recordSortCol As Short
    '	Public recordSortWay As String

    '	Public catSortCol As Short
    '	Public catSortWay As String

    '	Public stySortCol As Short
    '	Public stySortWay As String

    '	Public temSortCol As Short
    '	Public temSortWay As String

    '	Public lanSortCol As Short
    '	Public lanSortWay As String

    '	Public topRecRow As Integer
    '	Public selRecRow As Integer
    '	Public prevRecRow As Integer

    '	Public prevJingleRow As Integer

    '	Public controlPressed_Categorization As Boolean

    '	Public Sub setMetaDataCategorizationOnStart()
    '		On Error GoTo ErrorHandler

    '		'Exit Sub

    '		With frm42MetaData.frmEmbedCategorization
    '			'************
    '			'*** songs
    '			'************
    '			'UPGRADE_ISSUE: Control pctCategorization could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.pctCategorization(0).backColor = &H80000005

    '			' receiver
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverLeft.Left = 20
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverLeft.Left = 20
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverLeft.Left = 20
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverLeft.Left = 20
    '			'UPGRADE_ISSUE: Control fraFitReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraFitReceiver.Left = 20

    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverLeft.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverLeft.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverLeft.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverLeft.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraFitReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraFitReceiver.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraFitReceiverInside could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraFitReceiverInside.backColor = &H80000005

    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(6).backColor = &H80000005
    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(4).backColor = &H80000005
    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(7).backColor = &H80000005

    '			' middle
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverMiddle.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraStyleReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverMiddle.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraTempoReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverMiddle.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverMiddle.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraActReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraActReceiverMiddle.backColor = &H80000005

    '			'UPGRADE_ISSUE: Control asxSourceCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceCategory.Caption = "-"
    '			'UPGRADE_ISSUE: Control asxSourceStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceStyle.Caption = "-"
    '			'UPGRADE_ISSUE: Control asxSourceTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceTempo.Caption = "-"
    '			'UPGRADE_ISSUE: Control asxSourceLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceLanguage.Caption = "-"
    '			'UPGRADE_ISSUE: Control asxSourceFit could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceFit.Caption = "-"
    '			'UPGRADE_ISSUE: Control asxSourceAct could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceAct.Caption = "-"
    '			'UPGRADE_ISSUE: Control asxSourceInList could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.asxSourceInList.Caption = "-"

    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(0).backColor = &H80000005
    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(1).backColor = &H80000005
    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(2).backColor = &H80000005
    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(3).backColor = &H80000005

    '			'UPGRADE_ISSUE: Control lblSourceCategoryID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceCategoryID.Visible = False
    '			'UPGRADE_ISSUE: Control lblSourceStyleID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceStyleID.Visible = False
    '			'UPGRADE_ISSUE: Control lblSourceTempoID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceTempoID.Visible = False
    '			'UPGRADE_ISSUE: Control lblSourceLanguageID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceLanguageID.Visible = False
    '			'UPGRADE_ISSUE: Control lblSourceFitID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceFitID.Visible = False
    '			'UPGRADE_ISSUE: Control lblSourceActID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceActID.Visible = False
    '			'UPGRADE_ISSUE: Control lblSourceInListID could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSourceInListID.Visible = False

    '			' right
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSongSender.backColor = &H80000005
    '			'UPGRADE_ISSUE: Control lblSongCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSongCount.backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)

    '			'************
    '			'*** jingles
    '			'************
    '			'UPGRADE_ISSUE: Control pctCategorization could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.pctCategorization(1).backColor = &H80000005
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleSender.backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)

    '			'UPGRADE_ISSUE: Control lblJingleCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblJingleCount.backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)
    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleGroupReceiver.backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)

    '			'UPGRADE_ISSUE: Control fraSourceJingleInAutomaticSelection could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSourceJingleInAutomaticSelection.backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)
    '			'UPGRADE_ISSUE: Control fraSourceJingleInAutomaticSelectionInside could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSourceJingleInAutomaticSelectionInside.backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)
    '			'UPGRADE_ISSUE: Control lblGrouping could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblGrouping(5).backColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataCategorizationOnStart: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub resizeCategorizationInMetadata(ByVal callerForm As System.Windows.Forms.Form)
    '10: On Error GoTo ErrorHandler

    '60: With callerForm
    '70: If frm42MetaData.pctForm(11).Visible = True Then
    '				frm42MetaData.pctForm(11).Visible = False
    '80: .Width = VB6.TwipsToPixelsX(VB6.PixelsToTwipsX(frm42MetaData.pctForm(11).ClientRectangle.Width)) ' * Screen.TwipsPerPixelX
    '90: .Height = VB6.TwipsToPixelsY(VB6.PixelsToTwipsY(frm42MetaData.pctForm(11).ClientRectangle.Height)) ' * Screen.TwipsPerPixelY
    '100: .SetBounds(0, 0, 0, 0, Windows.Forms.BoundsSpecified.X Or Windows.Forms.BoundsSpecified.Y) ' trick don't let child form dissapear
    '				frm42MetaData.pctForm(11).Visible = True
    '110: End If
    '120: End With

    '140: Exit Sub
    'ErrorHandler: 
    '		frm42MetaData.pctForm(11).Visible = True
    '150: Call ErrorLogWrite("ERR", "resizeCategorizationInMetadata: " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub recordFlexInitSelector()
    '		On Error GoTo ErrorHandler
    '		Dim lCol As Short

    '		'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxRecordsSender 'frm42NetCategorization.flxRecordsSender
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.Clear()
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.Rows = 2
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.Cols = 11

    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.FixedRows = 1
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.FixedCols = 0

    '			' Column headings.
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 0) = sysCaptions_common_browser(1)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 1) = sysCaptions_common_browser(2)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 2) = sysCaptions_common_browser(5)

    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			For lCol = 0 To .Cols - 1
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(lCol) = 0
    '			Next lCol

    '			resizeRecordFlex()

    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Selector recordFlexInitSelector " & Err.Number & "  " & Err.Description)
    '	End Sub


    '	Public Sub setMetaDataCategorizationLayout_Songs(ByRef callerForm As System.Windows.Forms.Form, ByVal formWidth As Single, ByVal formHeight As Single, ByVal pctHolder As System.Windows.Forms.PictureBox)
    '		On Error GoTo ErrorHandler


    '		With pctHolder
    '			.Width = VB6.TwipsToPixelsX(formWidth)
    '			.Height = VB6.TwipsToPixelsY(formHeight)
    '			.SetBounds(0, 0, VB6.TwipsToPixelsX(formWidth), VB6.TwipsToPixelsY(formHeight))
    '		End With

    '		With frm42MetaData.frmEmbedCategorization
    '			' HEIGHT
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSongSender.height = formHeight - 140
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxRecordsSender.height = (.fraSongSender.height * VB6.TwipsPerPixelY) - 510

    '			' WIDTH
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSongSender.width = (formWidth * 60) / 100
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSongSender.Left = formWidth - (.fraSongSender.width + 20)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxRecordsSender.width = (.fraSongSender.width * VB6.TwipsPerPixelX) - 160
    '			'UPGRADE_ISSUE: Control txtSongSearchInLine could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.txtSongSearchInLine.width = .flxRecordsSender.width

    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverLeft.width = formWidth - (.fraSongSender.width + .fraCategoryReceiverMiddle.width + 60)
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverLeft.width = .fraCategoryReceiverLeft.width
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverLeft.width = .fraCategoryReceiverLeft.width
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverLeft.width = .fraCategoryReceiverLeft.width
    '			'UPGRADE_ISSUE: Control fraFitReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraFitReceiver.width = .fraCategoryReceiverLeft.width


    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverMiddle.Left = .fraCategoryReceiverLeft.Left + .fraCategoryReceiverLeft.width + 10
    '			'UPGRADE_ISSUE: Control fraStyleReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
    '			'UPGRADE_ISSUE: Control fraTempoReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
    '			'UPGRADE_ISSUE: Control fraActReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraActReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left

    '			' category
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnRaiseCategoryReceiver.Left = (.fraCategoryReceiverLeft.width * VB6.TwipsPerPixelX) - 340
    '			'UPGRADE_ISSUE: Control btnCountCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnCountCategoryReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnSourceIsCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsCategory.Left = .btnRaiseCategoryReceiver.Left

    '			'UPGRADE_ISSUE: Control btnRaiseStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnRaiseStyleReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnCountStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnCountStyleReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnSourceIsStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsStyle.Left = .btnRaiseCategoryReceiver.Left

    '			'UPGRADE_ISSUE: Control btnRaiseTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnRaiseTempoReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnCountTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnCountTempoReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnSourceIsTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsTempo.Left = .btnRaiseCategoryReceiver.Left

    '			'UPGRADE_ISSUE: Control btnRaiseLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnRaiseLanguageReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnCountLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnCountLanguageReceiver.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnSourceIsLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsLanguage.Left = .btnRaiseCategoryReceiver.Left

    '			'UPGRADE_ISSUE: Control fraFitReceiverInside could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraFitReceiverInside.Left = .btnRaiseCategoryReceiver.Left - .fraFitReceiverInside.width
    '			'UPGRADE_ISSUE: Control btnSourceIsFit could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsFit.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnSourceIsAct could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsAct.Left = .btnRaiseCategoryReceiver.Left
    '			'UPGRADE_ISSUE: Control btnSourceIsInList could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsInList.Left = .btnRaiseCategoryReceiver.Left

    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxCategoryReceiver.width = .btnRaiseCategoryReceiver.Left - 100
    '			'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxStyleReceiver.width = .flxCategoryReceiver.width
    '			'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxTempoReceiver.width = .flxCategoryReceiver.width
    '			'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxLanguageReceiver.width = .flxCategoryReceiver.width


    '			'        .flxRecordsSender.Left = 10
    '			'        .flxRecordsSender.Width = .fraSongSender.Width - 160
    '			'        .txtSongSearchInLine.Width = .flxRecordsSender.Width - .btnOpenSongInPlaylistEditor.Width - 100
    '			'        .shaSongflxGrid.Left = 0
    '			'
    '			'        .asxInfoPanel_Songs.Width = .flxRecordsSender.Width
    '			'
    '			'        .asxDragInfo_Songs.Width = .flxRecordsSender.Width - .asxDrag_Songs.Width - 100
    '			'
    '			'        .lblShowInfo_Songs.Width = .asxInfoPanel_Songs.Width - 240
    '			'
    '			'        .btnOpenSongInPlaylistEditor.Left = .flxRecordsSender.Width - .btnOpenSongInPlaylistEditor.Width
    '			'
    '			'        .btnDeselect_Songs.Left = .asxInfoPanel_Songs.Left + .asxInfoPanel_Songs.Width - .btnDeselect_Songs.Width
    '			'        .btnSelectAllInList_Songs.Left = .btnDeselect_Songs.Left - .btnSelectAllInList_Songs.Width - 30
    '			'
    '			'        .btnDeleteAll.Left = .btnSelectAllInList_Songs.Left - .btnDeleteAll.Width - 30
    '			'        .btnDeleteSongsFromHit.Left = .btnDeleteAll.Left - .btnDeleteSongsFromHit.Width - 30
    '			'
    '			'        .asxDrag_Songs.Left = .asxInfoPanel_Songs.Left
    '			'
    '			'
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			If .flxRecordsSender.width > 7000 Then
    '				toShowSongRestData = True
    '			Else
    '				toShowSongRestData = False
    '			End If

    '			resizeRecordFlex()


    '			resizeMetaDataGroupingReceiverHeights(formHeight)


    '			' common

    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxCategoryReceiver.height = (.fraCategoryReceiverLeft.height * VB6.TwipsPerPixelY) - 140
    '			'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxStyleReceiver.height = (.fraStyleReceiverLeft.height * VB6.TwipsPerPixelY) - 140
    '			'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxTempoReceiver.height = (.fraTempoReceiverLeft.height * VB6.TwipsPerPixelY) - 140
    '			'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxLanguageReceiver.height = (.fraLanguageReceiverLeft.height * VB6.TwipsPerPixelY) - 140

    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverLeft.top = .fraSongSender.top
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverLeft.top = .fraCategoryReceiverLeft.top + heightPlaceGroupingFifth
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverLeft.top = .fraStyleReceiverLeft.top + heightPlaceGroupingFifth
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverLeft.top = .fraTempoReceiverLeft.top + heightPlaceGroupingFifth
    '			'UPGRADE_ISSUE: Control fraFitReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraFitReceiver.top = .fraLanguageReceiverLeft.top + heightPlaceGroupingFifth

    '			'UPGRADE_ISSUE: Control lblSongCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSongCount.top = .fraSongSender.top + .fraSongSender.height + 10
    '			'UPGRADE_ISSUE: Control lblSongCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblSongCount.Left = .fraSongSender.Left

    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control lblSongCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSelectAllInList_Songs.top = .lblSongCount.top
    '			'UPGRADE_ISSUE: Control btnDeselect_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnDeselect_Songs.top = .btnSelectAllInList_Songs.top
    '			'UPGRADE_ISSUE: Control btnDeleteSongsFromHit could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnDeleteSongsFromHit.top = .btnSelectAllInList_Songs.top
    '			'UPGRADE_ISSUE: Control btnDeleteAll could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnDeleteAll.top = .btnSelectAllInList_Songs.top

    '			'UPGRADE_ISSUE: Control lblShowInfo_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblShowInfo_Songs.Left = .fraSongSender.Left
    '			'UPGRADE_ISSUE: Control lblShowInfo_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblShowInfo_Songs.top = .btnSelectAllInList_Songs.top + .btnSelectAllInList_Songs.height + 10
    '			'UPGRADE_ISSUE: Control lblShowInfo_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraSongSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblShowInfo_Songs.width = .fraSongSender.width

    '			'UPGRADE_ISSUE: Control fraCategoryReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraCategoryReceiverMiddle.top = .fraCategoryReceiverLeft.top
    '			'UPGRADE_ISSUE: Control fraStyleReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraStyleReceiverMiddle.top = .fraStyleReceiverLeft.top
    '			'UPGRADE_ISSUE: Control fraTempoReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraTempoReceiverMiddle.top = .fraTempoReceiverLeft.top
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraLanguageReceiverMiddle.top = .fraLanguageReceiverLeft.top
    '			'UPGRADE_ISSUE: Control fraActReceiverMiddle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraFitReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraActReceiverMiddle.top = .fraFitReceiver.top

    '			resizeCategorizationGrid_Category()
    '			resizeCategorizationGrid_Style()
    '			resizeCategorizationGrid_Tempo()
    '			resizeCategorizationGrid_Language()

    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataCategorizationLayout_Songs: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub resizeMetaDataGroupingReceiverHeights(ByRef formHeight As Single)
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			heightPlaceGrouping = formHeight
    '			heightPlaceGroupingFifth = (heightPlaceGrouping / 5) - 10

    '			Select Case receiverIsRised
    '				Case "category"
    '					'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraCategoryReceiverLeft.height = heightPlaceGrouping - 30

    '					'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseCategoryReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollUp Then .btnRaiseCategoryReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollUp
    '					'UPGRADE_ISSUE: Control btnRaiseStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseStyleReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseTempoReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseLanguageReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown

    '				Case "style"
    '					'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraStyleReceiverLeft.height = heightPlaceGrouping - heightPlaceGroupingFifth - 30

    '					'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseCategoryReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseStyleReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollUp Then .btnRaiseStyleReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollUp
    '					'UPGRADE_ISSUE: Control btnRaiseTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseTempoReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseLanguageReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown

    '				Case "tempo"
    '					'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraStyleReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraTempoReceiverLeft.height = heightPlaceGrouping - (2 * heightPlaceGroupingFifth) - 30

    '					'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseCategoryReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseStyleReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseTempoReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollUp Then .btnRaiseTempoReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollUp
    '					'UPGRADE_ISSUE: Control btnRaiseLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseLanguageReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown

    '				Case "language"
    '					'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraStyleReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraTempoReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraLanguageReceiverLeft.height = heightPlaceGrouping - (3 * heightPlaceGroupingFifth) - 30

    '					'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseCategoryReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseStyleReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseTempoReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseLanguageReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollUp Then .btnRaiseLanguageReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollUp

    '				Case Else
    '					'UPGRADE_ISSUE: Control fraCategoryReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraStyleReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraStyleReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraTempoReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraTempoReceiverLeft.height = heightPlaceGroupingFifth
    '					'UPGRADE_ISSUE: Control fraLanguageReceiverLeft could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.fraLanguageReceiverLeft.height = heightPlaceGroupingFifth

    '					'UPGRADE_ISSUE: Control btnRaiseCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseCategoryReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseStyleReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseTempoReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '					'UPGRADE_ISSUE: Control btnRaiseLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .btnRaiseLanguageReceiver.SystemGraphic <> AIFCmp1.IFCSBButtonStyles.sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = AIFCmp1.IFCSBButtonStyles.sbbsScrollDown
    '			End Select
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "resizeMetaDataGroupingReceiverHeights: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub resizeRecordFlex()
    '		On Error GoTo ErrorHandler

    '		Dim flexWidthMain As Integer
    '		Dim flexWidthRest As Integer

    '		'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxRecordsSender
    '			If toShowSongRestData = True Then

    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 600 * fontSizeWidthCoeff ' length
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(19) = 600 * fontSizeWidthCoeff ' year

    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				flexWidthMain = (.width - (.ColWidth(2) + .ColWidth(19) + 260)) * 0.6 ' length + scrollbar + year
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				flexWidthRest = (.width - (.ColWidth(2) + .ColWidth(19) + 260)) * 0.4 ' length + scrollbar + year

    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = flexWidthMain / 2
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = flexWidthMain / 2

    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(39) = flexWidthRest / 2
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(40) = flexWidthRest / 2
    '			Else
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 600 * fontSizeWidthCoeff ' length
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(19) = 600 * fontSizeWidthCoeff ' year

    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				flexWidthMain = .width - (.ColWidth(2) + 260) ' length and scrollbar
    '				flexWidthRest = 0

    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = flexWidthMain / 2
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = flexWidthMain / 2
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(39) = flexWidthRest
    '				'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(40) = flexWidthRest
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Selector resizeRecordFlex " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub setMetaDataCategorizationLayout_Jingles(ByRef callerForm As System.Windows.Forms.Form, ByVal formWidth As Single, ByVal formHeight As Single, ByVal pctHolder As System.Windows.Forms.PictureBox)
    '		On Error GoTo ErrorHandler


    '		With pctHolder
    '			.Width = VB6.TwipsToPixelsX(formWidth)
    '			.Height = VB6.TwipsToPixelsY(formHeight)
    '			.SetBounds(0, 0, VB6.TwipsToPixelsX(formWidth), VB6.TwipsToPixelsY(formHeight))
    '		End With

    '		With frm42MetaData.frmEmbedCategorization
    '			' HEIGHT
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleSender.height = formHeight - 140
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxJinglesSender.height = (.fraJingleSender.height * VB6.TwipsPerPixelY) - 510

    '			' WIDTH
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleSender.width = (formWidth * 60) / 100
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleSender.Left = formWidth - (.fraJingleSender.width + 20)
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxJinglesSender.width = (.fraJingleSender.width * VB6.TwipsPerPixelX) '- 160
    '			'UPGRADE_ISSUE: Control txtJingleSearchInLine could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.txtJingleSearchInLine.width = .flxJinglesSender.width

    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleGroupReceiver.width = formWidth - (.fraJingleSender.width + 60)
    '			'UPGRADE_ISSUE: Control btnCountJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnCountJingleGroupReceiver.Left = (.fraJingleGroupReceiver.width * VB6.TwipsPerPixelX) - 340
    '			'UPGRADE_ISSUE: Control btnSourceIsJingleGroup could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnCountJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsJingleGroup.Left = .btnCountJingleGroupReceiver.Left
    '			'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnCountJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxJingleGroupReceiver.width = .btnCountJingleGroupReceiver.Left - 100

    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraJingleGroupReceiver.height = .fraJingleSender.height
    '			'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.flxJingleGroupReceiver.height = (.fraJingleGroupReceiver.height * VB6.TwipsPerPixelY) - 140

    '			'UPGRADE_ISSUE: Control lblJingleCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblJingleCount.top = .fraJingleSender.top + .fraJingleSender.height + 10
    '			'UPGRADE_ISSUE: Control lblJingleCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblJingleCount.Left = .fraJingleSender.Left

    '			'UPGRADE_ISSUE: Control btnDeleteJinglesFromGroup could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control lblJingleCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnDeleteJinglesFromGroup.top = .lblJingleCount.top
    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Jingles could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnDeleteJinglesFromGroup could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSelectAllInList_Jingles.top = .btnDeleteJinglesFromGroup.top
    '			'UPGRADE_ISSUE: Control btnDeselect_Jingles could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnDeleteJinglesFromGroup could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnDeselect_Jingles.top = .btnDeleteJinglesFromGroup.top

    '			'UPGRADE_ISSUE: Control lblShowInfo_Jingles could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblShowInfo_Jingles.Left = .fraJingleSender.Left
    '			'UPGRADE_ISSUE: Control lblShowInfo_Jingles could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnSelectAllInList_Jingles could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblShowInfo_Jingles.top = .btnSelectAllInList_Jingles.top + .btnSelectAllInList_Jingles.height + 10
    '			'UPGRADE_ISSUE: Control lblShowInfo_Jingles could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.lblShowInfo_Jingles.width = .fraJingleSender.width

    '			resizeCategorizationGrid_Jingles()
    '			resizeJinglesFlex()

    '			' bottom in automatic
    '			'UPGRADE_ISSUE: Control fraSourceJingleInAutomaticSelection could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSourceJingleInAutomaticSelection.width = .fraJingleGroupReceiver.width
    '			'UPGRADE_ISSUE: Control fraSourceJingleInAutomaticSelection could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control fraJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSourceJingleInAutomaticSelection.top = .fraJingleGroupReceiver.top + .fraJingleGroupReceiver.height
    '			'UPGRADE_ISSUE: Control btnSourceIsAutomaticSelection could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnCountJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.btnSourceIsAutomaticSelection.Left = .btnCountJingleGroupReceiver.Left
    '			'UPGRADE_ISSUE: Control fraSourceJingleInAutomaticSelectionInside could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_ISSUE: Control btnSourceIsAutomaticSelection could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.fraSourceJingleInAutomaticSelectionInside.Left = .btnSourceIsAutomaticSelection.Left - .fraSourceJingleInAutomaticSelectionInside.width

    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setMetaDataCategorizationLayout_Jingles: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************
    '	'**** SONGS
    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************


    '	Public Sub SelectorFlexInit()
    '		On Error GoTo ErrorHandler

    '		Dim lCol As Short
    '		Dim maxWidth As Single

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control pctCategoryHolder could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			maxWidth = .pctCategoryHolder.width * VB6.TwipsPerPixelX

    '			' selector
    '			'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxSelectorCategory

    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.width = maxWidth
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(70)

    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 300
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(0) + .ColWidth(2) + 300)
    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0

    '				'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol

    '			End With

    '			'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxSelectorStyle
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.width = maxWidth
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(76)

    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(2) + 300)
    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0


    '				'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With

    '			'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxSelectorTempo
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.width = maxWidth
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(128)

    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(2) + 300)
    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0


    '				'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With

    '			'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxSelectorLanguage
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.width = maxWidth
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(77)

    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - 800
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(2) + 300)
    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0


    '				'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "categorization SelectorFlexInit: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub CategorizationReceiverFlexInit()
    '		On Error GoTo ErrorHandler

    '		Dim lCol As Short

    '		With frm42MetaData.frmEmbedCategorization
    '			' receivers
    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxCategoryReceiver
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(70)

    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 300
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = 2340
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0

    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With

    '			'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxStyleReceiver
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(76)

    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = 2640
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0


    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With

    '			'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxTempoReceiver
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(128)

    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = 2640
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0

    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With

    '			'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxLanguageReceiver
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 11

    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				' Column headings.
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(77)

    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = 2640
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 700
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0

    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 4 To .Cols - 1
    '					'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '				Next lCol
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "categorization CategorizationReceiverFlexInit: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub resizeCategorizationGrid_Category()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxCategoryReceiver
    '				'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(0) + .ColWidth(2) + 260)
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Category: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub resizeCategorizationGrid_Style()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxStyleReceiver
    '				'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(2) + 260)
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Style: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub resizeCategorizationGrid_Tempo()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxTempoReceiver
    '				'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(2) + 260)
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Tempo: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub resizeCategorizationGrid_Language()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxLanguageReceiver
    '				'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(2) + 260)
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Language: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************
    '	'**** JINGLES
    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************
    '	Public Sub jingleCategoryFlexInit_Categorization()
    '		On Error GoTo ErrorHandler

    '		Dim maxWidth As Single

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxJingleGroupReceiver
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 8

    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 0) = "" ' ID
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(72) ' title
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 4) = sysCaptions_selector_expression(18)

    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = 3900 '4060
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 0
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(4) = 700 '540
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(5) = 0
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(6) = 0
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(7) = 0

    '			End With

    '			'UPGRADE_ISSUE: Control pctCategoryHolder could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			maxWidth = .pctCategoryHolder.width * VB6.TwipsPerPixelX

    '			'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxSelectorJingle
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.width = maxWidth
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Clear()
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Rows = 2
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Cols = 8

    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedRows = 1
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.FixedCols = 0

    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 0) = ""
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 1) = sysCaptions_common_metadata(72) '"Szignál - csoport"
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.TextMatrix(0, 4) = sysCaptions_selector_expression(18)

    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(0) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(2) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(3) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(4) = 540
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(5) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(6) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(7) = 0
    '				'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = maxWidth - (.ColWidth(4) + 260)


    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "jingleCategoryFlexInit_Categorization: " & Err.Number & "  " & Err.Description & "  " & Erl())
    '	End Sub

    '	Public Sub resizeCategorizationGrid_Jingles()
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxJingleGroupReceiver
    '				'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(1) = .width - (.ColWidth(4) + 260)
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Jingles: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub jingleFlexInitCategorization()
    '		On Error GoTo ErrorHandler

    '		Dim lCol As Short

    '		'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxJinglesSender
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.Clear()
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.Rows = 2
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.Cols = 21

    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.FixedRows = 1
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.FixedCols = 0

    '			' Column headings.
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 0) = sysCaptions_common_browser(22)
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 1) = sysCaptions_common_browser(5)


    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			For lCol = 0 To .Cols - 1
    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.ColWidth(lCol) = 0
    '			Next lCol

    '			'resizeJingleFlex

    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "jingleFlexInitCategorization: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub resizeJinglesFlex()
    '10: On Error GoTo ErrorHandler

    '20: 'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxJinglesSender
    '30: 'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.ColWidth(1) = 600 * fontSizeWidthCoeff
    '40: 'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.ColWidth(13) = 1300 * fontSizeWidthCoeff
    '50: 'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.ColWidth(18) = 1000 * fontSizeWidthCoeff


    '60: 'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.ColWidth(0) = .width - (.ColWidth(1) + .ColWidth(13) + .ColWidth(18) + 260)
    '70: End With

    '80: Exit Sub
    'ErrorHandler: 
    '90: Call ErrorLogWrite("ERR", "resizeJinglesFlex: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub JingleSetHeaderSender()
    '		'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxJinglesSender
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 0) = sysCaptions_common_browser(22)
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 1) = sysCaptions_common_browser(5)
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 13) = sysCaptions_common_metadata(219)
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 18) = "extID"

    '		End With
    '	End Sub
End Module