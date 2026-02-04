Attribute VB_Name = "modComGrouping_Layout"
Option Explicit

Public Sub resizeMetaDataGrouping()
On Error GoTo ErrorHandler
    
    With frm42NetGrouping
        If frm42MetaData.pctForm(8).Visible = True Then
            .Width = frm42MetaData.pctForm(8).ScaleWidth ' * Screen.TwipsPerPixelX
            .Height = frm42MetaData.pctForm(8).ScaleHeight ' * Screen.TwipsPerPixelY
            .Move 0, 0 ' trick don't let child form dissapear
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGrouping: " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataGroupingLayout()
On Error GoTo ErrorHandler
    
    Dim formWidth As Single
    Dim formHeight As Single
    
    With frm42NetGrouping
        formWidth = .Width / Screen.TwipsPerPixelX
        formHeight = (.Height / Screen.TwipsPerPixelY) - 10
    
    
        If .pctGrouping(4).Visible = True Then Call setMetaDataGroupingLayout_VoiceGroups(formWidth, formHeight)
    End With
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_VoiceGroups(ByVal formWidth As Single, ByVal formHeight As Single)
On Error GoTo ErrorHandler
    
    With frm42NetGrouping
        .pctGrouping(4).Width = formWidth
        .pctGrouping(4).Height = formHeight
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_VoiceGroups: " & Err.Number & "  " & Err.Description)
End Sub

