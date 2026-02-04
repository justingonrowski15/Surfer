Attribute VB_Name = "modComSetButton"
Option Explicit

Public Const btnColorRed As Long = &HFF&
Public Const btnColorOrange As Long = &H80FF&
Public Const btnColorGray As Long = &H808080
Public Const btnColorGreen As Long = &HC000&
Public Const btnColorBlue As Long = &HFF0000
Public Const btnColorBrown As Long = &H40C0&
Public Const btnColorBlack As Long = &H0&

Public Const btnColorYellow As Long = &HFFFF&

Public Const btnColorPurple As Long = &HC000C0


' other colors
Public Const btnColorCustomBlue As Long = &HC0C000
Public Const btnColorCustomBrown As Long = &HC0&
Public Const btnColorCustomGreen As Long = &H80FF80

Public Const btnColorDarkBlue As Long = &H800000

Public Const btnColorDarkGreen As Long = &H8000&



Public Sub setButton(buttonComponent As asxPowerButton, toEnable As Boolean, colorType As Long)
On Error GoTo ErrorHandler
    
    With buttonComponent
        Select Case toEnable
            Case True
                .Enabled = True
                .BackColor = colorType
            Case False
                .BackColor = &HC0C0C0
                .Enabled = False
        End Select
    End With
    DoEvents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setButton: " & Err.Number & "  " & Err.Description)
End Sub
