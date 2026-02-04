Attribute VB_Name = "modCommon_Internationalisation_MusicScheduler_Own"
Option Explicit


Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler

    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageMusicScheduler_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian

        Case Else
            setLanguageCommon_English
            setLanguageMusicScheduler_English
            setLanguageMetadata_English
            setLanguagePermissions_English
    End Select

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub
