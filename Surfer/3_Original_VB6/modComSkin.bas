Attribute VB_Name = "modComSkin"
Option Explicit

Public ResizeCanChangeSkin As Boolean
Public prevSize As Integer
Public skinIsSet As Boolean
Public m_cN As cNeoCaption
Public m_cSkin As cSkinConfiguration


Public m_cN_editor1 As cNeoCaption
Public m_cN_editor2 As cNeoCaption
Public m_cN_editor3 As cNeoCaption


Public m_cSkin_editor1 As cSkinConfiguration
Public m_cSkin_editor2 As cSkinConfiguration
Public m_cSkin_editor3 As cSkinConfiguration


Public Sub setSkin(selForm As Form)
On Error GoTo ErrorHandler

    If skinIsSet = True Then
        m_cN.Detach
        Set m_cN = Nothing
    End If
    
    Set m_cN = New cNeoCaption
    Call SelectSkin
    m_cN.Attach2 selForm, m_cSkin

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSkin: " & Err.Number)
    Resume Next
End Sub

Public Sub setSkinEditor(selected As Integer, selForm As Form)
On Error GoTo ErrorHandler

    If selected = 1 Then
        m_cN_editor1.Detach
        Set m_cN_editor1 = Nothing
        
        Set m_cN_editor1 = New cNeoCaption
        Set m_cSkin_editor1 = New cSkinConfiguration
        Call SelectSkinEditor1(m_cSkin_editor1)
        m_cN_editor1.Attach2 selForm, m_cSkin_editor1
    ElseIf selected = 2 Then
        m_cN_editor2.Detach
        Set m_cN_editor2 = Nothing
        
        Set m_cN_editor2 = New cNeoCaption
        Set m_cSkin_editor2 = New cSkinConfiguration
        Call SelectSkinEditor2(m_cSkin_editor2)
        m_cN_editor2.Attach2 selForm, m_cSkin_editor2
    Else
        m_cN_editor3.Detach
        Set m_cN_editor3 = Nothing
        
        Set m_cN_editor3 = New cNeoCaption
        Set m_cSkin_editor3 = New cSkinConfiguration
        Call SelectSkinEditor2(m_cSkin_editor3)
        m_cN_editor3.Attach2 selForm, m_cSkin_editor3
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSkinEditor: " & Err.Number)
    Resume Next
End Sub

Public Sub SelectSkin()
On Error GoTo ErrorHandler

Dim sFont As New StdFont
   Set m_cSkin = Nothing
   Set m_cSkin = New cSkinConfiguration
   With m_cSkin
    
         .name = "Roki"
         sFont.name = "Tahoma"
         sFont.Size = 8
         .ActiveCaptionColor = vbWhite
         .InActiveCaptionColor = vbWhite
         Set .CaptionFont = sFont
      
         .ActiveMenuColor = &H666666
         .ActiveMenuColorOver = &H0
         .InActiveMenuColor = &H333333
         .MenuBackgroundColor = &HFFFFFF
         
         Set .MenuFont = sFont
         
         Set .Caption = frmComSkinForm.picResource(0).Picture
         Set .Borders = frmComSkinForm.picResource(1).Picture
         
         .BorderHasInactiveVersion = True
         .ButtonHeight = 13
         .ButtonWidth = 14
         
         .ActiveLeftEnd = 54
         .ActiveRightStart = 81
         .ActiveRightEnd = 146
         
         .InactiveOffset = 210
         
         .LeftBorderWidth = 5
         .RightBorderWidth = 5
         
         .ControlButtonHasInactiveVersion = True
         .CustomControlButtonPosition = True
         .ControlButtonOffsetX = -6
         .ControlButtonOffsetY = 6
         
         .TitleStartOffsetY = 6
         .BottomSizingBorderHeight = 2
         .TopSizingBorderHeight = 2
         .MenuStartOffsetY = 0
         .DrawTitle = True
     
   End With
   skinIsSet = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectSkin: " & Err.Number)
    Resume Next
End Sub


Public Sub SelectSkinEditor1(m_cSkin As cSkinConfiguration)
On Error GoTo ErrorHandler

Dim sFont As New StdFont
   With m_cSkin
    
         .name = "RokiEditor1"
         sFont.name = "Tahoma"
         sFont.Size = 8
         .ActiveCaptionColor = vbWhite
         .InActiveCaptionColor = vbWhite
         Set .CaptionFont = sFont
      
         .ActiveMenuColor = &HFFFFFF
         .ActiveMenuColorOver = &HFFFFFF
         .InActiveMenuColor = &HFFFFFF
         .MenuBackgroundColor = &H404040
         Set .MenuFont = sFont
         
         Set .Caption = frmComSkinForm.picResource(0).Picture
         Set .Borders = frmComSkinForm.picResource(1).Picture
         
         .BorderHasInactiveVersion = True
         .ButtonHeight = 13
         .ButtonWidth = 14
         
         .ActiveLeftEnd = 54
         .ActiveRightStart = 81
         .ActiveRightEnd = 146
         
         .InactiveOffset = 210
         
         .LeftBorderWidth = 5
         .RightBorderWidth = 5
         
         .ControlButtonHasInactiveVersion = True
         .CustomControlButtonPosition = True
         .ControlButtonOffsetX = -6
         .ControlButtonOffsetY = 6
         
         .TitleStartOffsetY = 6
         .BottomSizingBorderHeight = 2
         .TopSizingBorderHeight = 2
         .MenuStartOffsetY = 0
         .DrawTitle = True
     
   End With
   skinIsSet = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectSkinEditor: " & Err.Number)
    Resume Next
End Sub

Public Sub SelectSkinEditor2(m_cSkin As cSkinConfiguration)
On Error GoTo ErrorHandler

Dim sFont As New StdFont
   With m_cSkin
    
         .name = "RokiEditor2"
         sFont.name = "Tahoma"
         sFont.Size = 7
         .ActiveCaptionColor = vbWhite
         .InActiveCaptionColor = vbWhite
         Set .CaptionFont = sFont
      
         .ActiveMenuColor = &HFFFFFF
         .ActiveMenuColorOver = &HFFFFFF
         .InActiveMenuColor = &HFFFFFF
         .MenuBackgroundColor = &H404040
         Set .MenuFont = sFont
         
         Set .Caption = frmComSkinForm.pctEditorResource.Picture
         Set .Borders = frmComSkinForm.pctEditorResource.Picture
         
         .BorderHasInactiveVersion = True
         .ButtonHeight = 0 '13
         .ButtonWidth = 0 '14
         
         .ActiveLeftEnd = 54
         .ActiveRightStart = 81
         .ActiveRightEnd = 146
         
         .InactiveOffset = 210
         
         .LeftBorderWidth = 5
         .RightBorderWidth = 5
         
         .ControlButtonHasInactiveVersion = True
         .CustomControlButtonPosition = True
         .ControlButtonOffsetX = -6
         .ControlButtonOffsetY = 6
         
         .TitleStartOffsetY = 1 '6
         .BottomSizingBorderHeight = 2
         .TopSizingBorderHeight = 2
         .MenuStartOffsetY = 0
         .DrawTitle = False
     
   End With
   skinIsSet = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectSkinEditor: " & Err.Number)
    Resume Next
End Sub


