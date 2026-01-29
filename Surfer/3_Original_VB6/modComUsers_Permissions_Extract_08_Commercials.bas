Attribute VB_Name = "modComUsers_Permissions_Extract_08_Commercials"
Option Explicit

Public Sub setPermissionLayout_08_Commercials()
On Error GoTo ErrorHandler
    
    With frm42Commercials
        
        .ToolbarOrders.Visible = PERM_APP_08_com_orders
        
        .ToolbarSoundSearch.Visible = PERM_APP_08_com_sounds
        
        setSoundComponentsLayoutByPermission "clear"
        
        .btnSystem(4).Visible = PERM_APP_08_com_framework
        
        If defAdsInvoiceUsed = 1 Then
            .btnSystem(5).Visible = PERM_APP_08_com_invoices
        Else
            .btnSystem(5).Visible = False
        End If
        
        .btnDetails(0).Visible = PERM_APP_08_com_database_details
        .btnDetails(1).Visible = PERM_APP_08_com_database_details
        .btnDetails(2).Visible = PERM_APP_08_com_database_details
        
        .btnOneSound.Visible = PERM_APP_08_com_sounds
        .btnMoreSounds.Visible = PERM_APP_08_com_sounds
        
        setButton .btnAutoDispo, PERM_APP_08_com_dispo_interval_autodispo, .btnAutoDispo.backColor
      

    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPermissionLayout_08_Commercials: " & Err.Number & "  " & Err.Description)
End Sub

'**************************************************************
'*** flxVoices_DblClick, load, AdOrdersClearFields
'**************************************************************
Public Sub setSoundComponentsLayoutByPermission(actionIs As String)
On Error GoTo ErrorHandler
    
    With frm42Commercials
        .ToolbarSounds.Visible = PERM_APP_08_com_sounds
        
        If actionIs = "show" Then
            .btnMam.Visible = PERM_APP_12_mam_flag_R
        Else
            .btnMam.Visible = False
        End If
        
        If actionIs <> "hidemam" And (PERM_APP_12_mam_flag_R = True And PERM_APP_08_com_newsounds_mam = True) Then
            .btnMamPlus.Visible = True
        Else
            .btnMamPlus.Visible = False
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSoundComponentsLayoutByPermission: " & Err.Number & "  " & Err.Description)
End Sub

