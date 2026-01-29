Option Strict Off
Option Explicit On
Module modComDB_MetaData_Controls
	
    '	Public Const highlightBackColor As Integer = &H80FFFF
    '	'UPGRADE_NOTE: normalBackColor was changed from a Constant to a Variable. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C54B49D7-5804-4D48-834B-B3D81E4C2F13"'
    '	Public normalBackColor As Integer = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White)

    '	'************************************************************************************************************
    '	'************************************************************************************************************
    '	'*** got focus functions
    '	'************************************************************************************************************
    '	'************************************************************************************************************
    '	' change to yellow if red
    '	Public Sub gotFocusText(ByRef txt As System.Windows.Forms.TextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If .ReadOnly = True Then Exit Sub
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) <> highlightBackColor Then .BackColor = System.Drawing.ColorTranslator.FromOle(highlightBackColor)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "GotFocusText:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub gotFocusTextPrompt(ByRef txt As System.Windows.Forms.MaskedTextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			.SelectionStart = 0
    '			.SelectionLength = 1 'Len(.text)
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = normalBackColor Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "GotFocusTextPrompt:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub gotFocusRtf(ByRef txt As System.Windows.Forms.RichTextBox, ByRef sha As Microsoft.VisualBasic.PowerPacks.Shape)
    '		On Error GoTo ErrorHandler


    '		With txt
    '			If .ReadOnly = True Then Exit Sub
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) <> highlightBackColor Then .BackColor = System.Drawing.ColorTranslator.FromOle(highlightBackColor)
    '		End With

    '		If System.Drawing.ColorTranslator.ToOle(sha.BackColor) <> highlightBackColor Then sha.BackColor = System.Drawing.ColorTranslator.FromOle(highlightBackColor)

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "gotFocusRtf:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub lostFocusText(ByRef txt As System.Windows.Forms.TextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = highlightBackColor Then .BackColor = System.Drawing.ColorTranslator.FromOle(normalBackColor)
    '			'If Len(Trim$(.text)) = 0 Then .text = "-"
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "lostFocusText:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub lostFocusTextWithPrompt(ByRef txt As System.Windows.Forms.MaskedTextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = &H80FFFF Then .BackColor = System.Drawing.Color.White
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "lostFocusText:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub lostFocusRtf(ByRef txt As System.Windows.Forms.RichTextBox, ByRef sha As Microsoft.VisualBasic.PowerPacks.Shape)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = highlightBackColor Then .BackColor = System.Drawing.Color.White
    '		End With

    '		If System.Drawing.ColorTranslator.ToOle(sha.BackColor) = highlightBackColor Then sha.BackColor = System.Drawing.Color.White

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "lostFocusRtf:" & Err.Number & "" & Err.Description)
    '	End Sub

    '    Public Sub gotFocusDataCBO(ByRef cbo As ComboBox)
    '        On Error GoTo ErrorHandler

    '        With cbo
    '            If .Locked = True Then Exit Sub
    '            If System.Drawing.ColorTranslator.ToOle(.BackColor) <> highlightBackColor Then .BackColor = System.Drawing.ColorTranslator.FromOle(highlightBackColor)
    '        End With

    '        Exit Sub
    'ErrorHandler:
    '        Call ErrorLogWrite("ERR", "GotFocusDataCBO:" & Err.Number & "" & Err.Description)
    '    End Sub

    '    Public Sub lostFocusDataCBO(ByRef cbo As ComboBox)
    '        On Error GoTo ErrorHandler

    '        With cbo
    '            If .Locked = True Then Exit Sub
    '            If System.Drawing.ColorTranslator.ToOle(.BackColor) = highlightBackColor Then .BackColor = System.Drawing.Color.White
    '        End With

    '        Exit Sub
    'ErrorHandler:
    '        Call ErrorLogWrite("ERR", "lostFocusDataCBO:" & Err.Number & "" & Err.Description)
    '    End Sub

    '	Public Sub gotFocusCBO(ByRef cbo As System.Windows.Forms.ComboBox)
    '		On Error GoTo ErrorHandler

    '		With cbo
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) <> highlightBackColor Then .BackColor = System.Drawing.ColorTranslator.FromOle(highlightBackColor)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "GotFocusCBO:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub lostFocusCBO(ByRef cbo As System.Windows.Forms.ComboBox)
    '		On Error GoTo ErrorHandler

    '		With cbo
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = highlightBackColor Then .BackColor = System.Drawing.Color.White
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "lostFocusCBO:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	' change to yellow if red
    '	Public Sub changeToYellowIfRedText(ByRef txt As System.Windows.Forms.TextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red) Then
    '				If Len(Trim(.Text)) > 1 Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "changeToYellowIfRedText:" & Err.Number & "" & Err.Description)
    '	End Sub



    '	Public Sub changeToYellowIfRedTextPrompt(ByRef txt As System.Windows.Forms.MaskedTextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If .BackColor.equals(System.Drawing.Color.Red) Then
    '				If Len(Trim(Replace(.Text, "_", ""))) > 1 Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "changeToYellowIfRedTextPrompt:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	' change to yellow if red
    '	Public Sub changeToYellowIfRedNumericText(ByRef txt As System.Windows.Forms.TextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red) Then
    '				If checkLongNumeric(.Text) > 0 Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "changeToYellowIfRedNumericText:" & Err.Number & "" & Err.Description)
    '	End Sub

    '	Public Sub changeToYellowIfRedRTF(ByRef txt As System.Windows.Forms.RichTextBox)
    '		On Error GoTo ErrorHandler

    '		With txt
    '			If .BackColor.equals(System.Drawing.Color.Red) Then
    '				If Len(Trim(.Text)) > 1 Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "changeToYellowIfRedRTF:" & Err.Number & "" & Err.Description)
    '	End Sub


    '    Public Sub changeToYellowIfRedDataCBO(ByRef cbo As ComboBox)
    '        On Error GoTo ErrorHandler

    '        'UPGRADE_NOTE: str was upgraded to str_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '        Dim str_Renamed As String

    '        With cbo
    '            If .BackColor.equals(System.Drawing.Color.Red) Then
    '                'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '                str_Renamed = .CtlText
    '                'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '                If Len(Trim(.CtlText)) > 1 Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '            End If
    '        End With

    '        Exit Sub
    'ErrorHandler:
    '        Call ErrorLogWrite("ERR", "changeToYellowIfRedDataCBO:" & Err.Number & "" & Err.Description)
    '    End Sub

    '	Public Sub changeToYellowIfRedCBO(ByRef cbo As System.Windows.Forms.ComboBox)
    '		On Error GoTo ErrorHandler

    '		'UPGRADE_NOTE: str was upgraded to str_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '		Dim str_Renamed As String

    '		With cbo
    '			If System.Drawing.ColorTranslator.ToOle(.BackColor) = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red) Then
    '				str_Renamed = .Text
    '				If Len(Trim(str_Renamed)) > 1 Then .BackColor = System.Drawing.ColorTranslator.FromOle(&H80FFFF)
    '			End If
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "changeToYellowIfRedCBO:" & Err.Number & "" & Err.Description)
    '	End Sub
End Module