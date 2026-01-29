Attribute VB_Name = "modComUsers_Permissions_Extract_04_Surfer"
Option Explicit



Public Sub setPermissionLayout_04_Surfer_SoundBrowser(ByVal selForm As Form)
On Error GoTo ErrorHandler
    
    
    With selForm
        
        .imgTop(0).Enabled = PERM_APP_04_sur_browser
        .imgTop(1).Enabled = PERM_APP_04_sur_fadeeditor
        .imgTop(2).Enabled = PERM_APP_04_sur_voiceeditor
        .imgTop(3).Enabled = PERM_APP_04_sur_jinglepalette
        
        
        activateTopButton "fadeeditor", 0
        activateTopButton "voicerecorder", 0
        activateTopButton "jinglepalette", 0
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionLayout_04_Surfer_SoundBrowser: " & Err.Number & "  " & Err.Description)
End Sub
