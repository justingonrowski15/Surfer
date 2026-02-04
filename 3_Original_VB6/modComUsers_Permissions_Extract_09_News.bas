Attribute VB_Name = "modComUsers_Permissions_Extract_09_News"
Option Explicit

Public Sub setPermissionLayout_09_News_NewsEditor()
On Error GoTo ErrorHandler
    
    With frm42NewsEditor
        
        If PERM_APP_09_nws_edit = True Then
            .btnListNew.Visible = True
        Else
            .btnListNew.Visible = False
        End If
        
        If PERM_APP_09_nws_blocks = True Then
            .btnShowOrHideBlocks.Visible = True
        Else
            .btnShowOrHideBlocks.Visible = False
            .cntBlocks.Visible = False
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPermissionLayout_09_News_NewsEditor: " & Err.Number & "  " & Err.Description)
End Sub

