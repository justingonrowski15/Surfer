Attribute VB_Name = "modComUsers_Permissions_Extract_12_MAM"
Option Explicit

Public Sub setPermissionLayout_12_Mam(ByVal searchForm As Form)
On Error GoTo ErrorHandler
    
    With searchForm
        .btnFlagButton(0).Enabled = PERM_APP_12_mam_flag_D
        .btnFlagButton(1).Enabled = PERM_APP_12_mam_flag_S
        .btnFlagButton(2).Enabled = PERM_APP_12_mam_flag_C
        .btnFlagButton(3).Enabled = PERM_APP_12_mam_flag_V
        .btnFlagButton(4).Enabled = PERM_APP_12_mam_flag_R
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionLayout_12_Mam: " & Err.Number & "  " & Err.Description)
End Sub

Public Function getFirstAvailableFlagButtonByPermission() As Integer
On Error GoTo ErrorHandler

    If PERM_APP_12_mam_flag_D = True Then
        getFirstAvailableFlagButtonByPermission = 0
    ElseIf PERM_APP_12_mam_flag_S = True Then
        getFirstAvailableFlagButtonByPermission = 1
    ElseIf PERM_APP_12_mam_flag_C = True Then
        getFirstAvailableFlagButtonByPermission = 2
    ElseIf PERM_APP_12_mam_flag_V = True Then
        getFirstAvailableFlagButtonByPermission = 3
    ElseIf PERM_APP_12_mam_flag_R = True Then
        getFirstAvailableFlagButtonByPermission = 4
    Else
        getFirstAvailableFlagButtonByPermission = -1
    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings getFirstAvailablePermissionFlagButton: " & Err.Number & "  " & Err.Description)
End Function

Public Function getFirstAvailableFieldGroupByFlagIndexAndPermission(buttonIndex As Integer) As Integer
On Error GoTo ErrorHandler
    
    Select Case buttonIndex
        Case 0 'songs
            If PERM_APP_12_mam_00_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 0
            ElseIf PERM_APP_12_mam_01_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 1
            ElseIf PERM_APP_12_mam_02_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 2
            ElseIf PERM_APP_12_mam_03_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 3
            ElseIf PERM_APP_12_mam_04_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 4
            ElseIf PERM_APP_12_mam_05_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 5
            ElseIf PERM_APP_12_mam_06_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 6
            ElseIf PERM_APP_12_mam_07_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 7
            ElseIf PERM_APP_12_mam_08_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 8
            ElseIf PERM_APP_12_mam_09_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 9
            ElseIf PERM_APP_12_mam_10_D = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 10
            Else
                getFirstAvailableFieldGroupByFlagIndexAndPermission = -1
            End If
            
        Case 1 ' jingles
            
            If PERM_APP_12_mam_00_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 0
            ElseIf PERM_APP_12_mam_01_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 1
            ElseIf PERM_APP_12_mam_02_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 2
            ElseIf PERM_APP_12_mam_03_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 3
            ElseIf PERM_APP_12_mam_04_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 4
            ElseIf PERM_APP_12_mam_05_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 5
            ElseIf PERM_APP_12_mam_06_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 6
            ElseIf PERM_APP_12_mam_07_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 7
            ElseIf PERM_APP_12_mam_08_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 8
            ElseIf PERM_APP_12_mam_09_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 9
            ElseIf PERM_APP_12_mam_10_S = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 10
            Else
                getFirstAvailableFieldGroupByFlagIndexAndPermission = -1
            End If
        
        Case 3 ' clx
            If PERM_APP_12_mam_07_C = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 7
            ElseIf PERM_APP_12_mam_08_C = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 8
            Else
                getFirstAvailableFieldGroupByFlagIndexAndPermission = -1
            End If
        
        Case 4 ' voices
            If PERM_APP_12_mam_00_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 0
            ElseIf PERM_APP_12_mam_01_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 1
            ElseIf PERM_APP_12_mam_02_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 2
            ElseIf PERM_APP_12_mam_03_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 3
            ElseIf PERM_APP_12_mam_04_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 4
            ElseIf PERM_APP_12_mam_05_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 5
            ElseIf PERM_APP_12_mam_06_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 6
            ElseIf PERM_APP_12_mam_07_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 7
            ElseIf PERM_APP_12_mam_08_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 8
            ElseIf PERM_APP_12_mam_10_V = True Then
                getFirstAvailableFieldGroupByFlagIndexAndPermission = 10
            Else
                getFirstAvailableFieldGroupByFlagIndexAndPermission = -1
            End If
    End Select
    
    
'    If PERM_APP_12_mam_flag_D = True Then
'        getFirstAvailableFlagButtonByPermission = 0
'    ElseIf PERM_APP_12_mam_flag_S = True Then
'        getFirstAvailableFlagButtonByPermission = 1
'    ElseIf PERM_APP_12_mam_flag_C = True Then
'        getFirstAvailableFlagButtonByPermission = 2
'    ElseIf PERM_APP_12_mam_flag_V = True Then
'        getFirstAvailableFlagButtonByPermission = 3
'    Else
'        getFirstAvailableFlagButtonByPermission = -1
'    End If

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings getFirstAvailableFieldGroupByFlagIndexAndPermission: " & Err.Number & "  " & Err.Description)
End Function


Public Function getFirstAvailablePermissionButton(ByVal selFlag As String)
On Error GoTo ErrorHandler

    

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings getFirstAvailablePermissionButton: " & Err.Number & "  " & Err.Description)
End Function

Public Sub setPermissionLayout_12_Mam_SearchForm(ByVal searchForm As Form)
On Error GoTo ErrorHandler
    
    With searchForm
        .btnSearchFlagButton(0).Enabled = PERM_APP_12_mam_flag_D
        .btnSearchFlagButton(1).Enabled = PERM_APP_12_mam_flag_S
        .btnSearchFlagButton(2).Enabled = PERM_APP_12_mam_flag_C
        .btnSearchFlagButton(3).Enabled = PERM_APP_12_mam_flag_V
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionLayout_12_Mam_SearchForm: " & Err.Number & "  " & Err.Description)
End Sub
