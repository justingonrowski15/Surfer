Option Strict Off
Option Explicit On
Module modComDB_MetaData_Features
	
    '	Public Function makeSimpleFile(ByVal inFileName As String) As String
    '		On Error GoTo ErrorHandler

    '		Dim outFileName As String

    '		'UPGRADE_WARNING: Couldn't resolve default property of object clearHunText(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		outFileName = clearHunText(inFileName)
    '		outFileName = Replace(outFileName, "'", "")
    '		outFileName = Replace(outFileName, "/", "")
    '		outFileName = Replace(outFileName, "--", "-")
    '		outFileName = Replace(outFileName, ".", "")
    '		outFileName = Replace(outFileName, ",", "")
    '		outFileName = Replace(outFileName, "+", " ")
    '		outFileName = Replace(outFileName, ";", "")
    '		outFileName = Replace(outFileName, "!", "")
    '		outFileName = Replace(outFileName, "?", "")
    '		outFileName = Replace(outFileName, "&", "_")

    '		makeSimpleFile = Trim(outFileName)

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "makeSimpleFile " & Err.Number & "  " & Err.Description)
    '	End Function

    '	Public Sub exportThisSound(ByVal sourceFile As String, ByVal selTitle As String)
    '		On Error GoTo ErrorHandler

    '		Dim saveFile As String
    '		Dim thisExtension As String

    '		thisExtension = GetSoundExtension(sourceFile)

    '		saveFile = makeSimpleFile(Trim(selTitle))

    '		If Len(saveFile) = 0 Then saveFile = "export-" & VB6.Format(Now, "yymmdd_HHMMss")

    '		'UPGRADE_WARNING: CommonDialog variable was not upgraded Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="671167DC-EA81-475D-B690-7A40C7BF4A23"'
    '		With frm42MetaData.dlgMetaData
    '			'UPGRADE_WARNING: The CommonDialog CancelError property is not supported in Visual Basic .NET. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="8B377936-3DF7-4745-AA26-DD00FA5B9BE1"'
    '			.CancelError = True
    '			'UPGRADE_WARNING: FileOpenConstants constant FileOpenConstants.cdlOFNHideReadOnly was upgraded to OpenFileDialog.ShowReadOnly which has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="DFCDE711-9694-47D7-9C50-45A99CD8E91E"'
    '			'UPGRADE_WARNING: MSComDlg.CommonDialog property frm42MetaData.dlgMetaData.Flags was upgraded to frm42MetaData.dlgMetaDataOpen.ShowReadOnly which has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="DFCDE711-9694-47D7-9C50-45A99CD8E91E"'
    '			'UPGRADE_WARNING: FileOpenConstants constant FileOpenConstants.cdlOFNHideReadOnly was upgraded to OpenFileDialog.ShowReadOnly which has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="DFCDE711-9694-47D7-9C50-45A99CD8E91E"'
    '			.ShowReadOnly = False
    '			'UPGRADE_WARNING: MSComDlg.CommonDialog property frm42MetaData.dlgMetaData.Flags was upgraded to frm42MetaData.dlgMetaDataSave.OverwritePrompt which has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="DFCDE711-9694-47D7-9C50-45A99CD8E91E"'
    '			.OverwritePrompt = True
    '			'UPGRADE_WARNING: MSComDlg.CommonDialog property frm42MetaData.dlgMetaData.Flags was upgraded to frm42MetaData.dlgMetaDataOpen.CheckPathExists which has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="DFCDE711-9694-47D7-9C50-45A99CD8E91E"'
    '			.CheckPathExists = True
    '			'.Filter = sysCaptions_common_dialog(6) & " (*.*)|*.*|RTF (*.mp1)|*.rtf|Szövegfájlok(*.txt)|*.txt"
    '			.Title = sysCaptions_common_dialog(11) '"Hanganyag exportálása"
    '			.InitialDirectory = defSoundExportPath
    '			.FileName = saveFile 'makeSimpleFile(saveFile)

    '			.ShowDialog()

    '			saveFile = .FileName 'makeSimpleFile(.FileName)

    '			Call sWriteINI2("Export", "Path", .InitialDirectory, INIFileNameThisApp)
    '		End With

    '		System.Windows.Forms.Application.DoEvents()

    '		With frm42MetaData

    '			.fraMetadataProgressbar.Visible = True
    '			'UPGRADE_WARNING: Form method frm42MetaData.ZOrder has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6BA9B8D2-2A32-4B6E-8D36-44949974A5B4"'
    '			.BringToFront()
    '			Call CopyFast(sourceFile, saveFile & "." & thisExtension, .pgbMetadata)

    '			.fraMetadataProgressbar.Visible = False
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Select Case Err.Number
    '			Case 32755 '  Dialog Cancelled
    '			Case Else
    '				Call ErrorLogWrite("ERR", "exportThisSound: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		End Select
    '	End Sub

    '	Public Sub setPerformerPic(ByRef performerPic As String, ByRef toolTip As String)
    '		On Error GoTo ErrorHandler

    '		If sFileExist(performerPic) = False Then
    '			If metaDataFlagIs = "D" Then
    '				MsgBox("Az elõadói kép nem található: " & toolTip)
    '			Else
    '				MsgBox("A voice kép nem található: " & toolTip)
    '			End If
    '			Exit Sub
    '		End If

    '		With frm42MetaData.pctPicture(0)
    '			.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
    '			'UPGRADE_WARNING: Picture has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
    '			.BackgroundImage = System.Drawing.Image.FromFile(performerPic)
    '			'UPGRADE_ISSUE: PictureBox property pctPicture.ScaleMode was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '            .ScaleMode = 3
    '			'UPGRADE_ISSUE: PictureBox property pctPicture.AutoRedraw was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '            .AutoRedraw = True
    '			'UPGRADE_ISSUE: Panel property frm42MetaData.pctPicture(0).BackgroundImage will be tiled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="ED2DEFAA-C59C-4EDB-AF23-73A16C92C3AC"'
    '			'UPGRADE_ISSUE: Picture property pctPicture.Picture.height was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			'UPGRADE_ISSUE: Picture property pctPicture.Picture.width was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			'UPGRADE_ISSUE: Panel property frm42MetaData.pctPicture().BackgroundImage will be tiled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="ED2DEFAA-C59C-4EDB-AF23-73A16C92C3AC"'
    '			'UPGRADE_ISSUE: PictureBox method pctPicture.PaintPicture was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.PaintPicture(.BackgroundImage, 0, 0, VB6.PixelsToTwipsX(.ClientRectangle.Width), VB6.PixelsToTwipsY(.ClientRectangle.Height), 0, 0, .BackgroundImage.Width / 26.46, .BackgroundImage.Height / 26.46)
    '			frm42MetaData.ToolTip1.SetToolTip(frm42MetaData.pctPicture(0), toolTip)
    '			'UPGRADE_ISSUE: PictureBox property pctPicture.AutoRedraw was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.AutoRedraw = False
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setPerformerPic: " & Err.Number & " " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub setSongPic(ByRef songPic As String, ByRef toolTip As String)
    '10: On Error GoTo ErrorHandler

    '20: If sFileExist(songPic) = False Then
    '30: MsgBox("Az dal képe nem található: " & toolTip)
    '40: Exit Sub
    '50: End If

    '60: With frm42MetaData.pctPicture(1)
    '70: .BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
    '			'UPGRADE_WARNING: Picture has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
    '			.BackgroundImage = System.Drawing.Image.FromFile(songPic)
    '80: 'UPGRADE_ISSUE: PictureBox property pctPicture.ScaleMode was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.ScaleMode = 3
    '90: 'UPGRADE_ISSUE: PictureBox property pctPicture.AutoRedraw was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.AutoRedraw = True
    '100: 'UPGRADE_ISSUE: Panel property frm42MetaData.pctPicture(1).BackgroundImage will be tiled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="ED2DEFAA-C59C-4EDB-AF23-73A16C92C3AC"'
    '			'UPGRADE_ISSUE: Picture property pctPicture.Picture.height was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			'UPGRADE_ISSUE: Picture property pctPicture.Picture.width was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			'UPGRADE_ISSUE: Panel property frm42MetaData.pctPicture().BackgroundImage will be tiled. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="ED2DEFAA-C59C-4EDB-AF23-73A16C92C3AC"'
    '			'UPGRADE_ISSUE: PictureBox method pctPicture.PaintPicture was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.PaintPicture(.BackgroundImage, 0, 0, VB6.PixelsToTwipsX(.ClientRectangle.Width), VB6.PixelsToTwipsY(.ClientRectangle.Height), 0, 0, .BackgroundImage.Width / 26.46, .BackgroundImage.Height / 26.46)
    '110: frm42MetaData.ToolTip1.SetToolTip(frm42MetaData.pctPicture(1), toolTip)
    '120: 'UPGRADE_ISSUE: PictureBox property pctPicture.AutoRedraw was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="CC4C7EC0-C903-48FC-ACCC-81861D12DA4A"'
    '			.AutoRedraw = False
    '130: End With

    '140: Exit Sub
    'ErrorHandler: 
    '150: Call ErrorLogWrite("ERR", "setSongPic: " & Err.Number & " " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub setThisSongWebPicture(ByRef songID As Integer, ByRef performerID As Integer)
    '		On Error GoTo ErrorHandler

    '		Dim songImageFile As String
    '		Dim performerImageFile As String

    '		songImageFile = defSongPicturePath & get42SoundPath("S", songID) & ".jpg"
    '		performerImageFile = defArtistPicturePath & get42SoundPath("P", performerID) & ".jpg"

    '		With frm42MetaData
    '			If sFileExist(songImageFile) = True Then
    '				.lblPicture(1).Visible = False
    '				Call setSongPic(songImageFile, "S" & VB6.Format(songID, "0000000") & ".jpg")
    '				'.cmdDownloadPicture(1).Visible = True
    '			Else
    '				.lblPicture(1).Visible = True
    '				.pctPicture(1).BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
    '				'UPGRADE_WARNING: Picture has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
    '				.pctPicture(1).BackgroundImage = Nothing
    '				'.cmdDownloadPicture(1).Visible = False
    '			End If

    '			If sFileExist(performerImageFile) Then
    '				.lblPicture(0).Visible = False
    '				Call setPerformerPic(performerImageFile, "P" & VB6.Format(performerID, "0000000") & ".jpg")
    '				'.cmdDownloadPicture(0).Visible = True
    '			Else
    '				.lblPicture(0).Visible = True
    '				.pctPicture(0).BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
    '				'UPGRADE_WARNING: Picture has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
    '				.pctPicture(0).BackgroundImage = Nothing
    '				'.cmdDownloadPicture(0).Visible = False
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setThisSongWebPicture: " & Err.Number & " " & Erl())
    '	End Sub

    '	Public Sub setThisVoiceWebPicture(ByRef voiceID As Integer)
    '		On Error GoTo ErrorHandler

    '		Dim voiceImageFile As String

    '		voiceImageFile = defVoicePicturePath & get42SoundPath("V", voiceID) & ".jpg"

    '		With frm42MetaData
    '			If sFileExist(voiceImageFile) = True Then
    '				.lblPicture(0).Visible = False
    '				Call setSongPic(voiceImageFile, "V" & VB6.Format(voiceID, "0000000") & ".jpg")
    '			Else
    '				.lblPicture(0).Visible = True
    '				.pctPicture(0).BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
    '				'UPGRADE_WARNING: Picture has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
    '				.pctPicture(0).BackgroundImage = Nothing
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setThisVoiceWebPicture: " & Err.Number & " " & Erl())
    '	End Sub
End Module