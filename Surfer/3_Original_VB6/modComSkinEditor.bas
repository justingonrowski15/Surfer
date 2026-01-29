Attribute VB_Name = "modComSkinEditor"
Option Explicit

Public m_cN As cNeoCaption
Public m_cSkin As cSkinConfiguration


Public m_cN_playlist As cNeoCaption
Public m_cN_soundsource As cNeoCaption
Public m_cN_statistics As cNeoCaption
Public m_cN_plussongs As cNeoCaption
Public m_cN_fixstartend As cNeoCaption

Public m_cSkin_playlist As cSkinConfiguration
Public m_cSkin_soundsource As cSkinConfiguration
Public m_cSkin_statistics As cSkinConfiguration
Public m_cSkin_plussongs As cSkinConfiguration
Public m_cSkin_fixstartend As cSkinConfiguration

Public Sub setSkinMain(selForm As Form)
On Error GoTo ErrorHandler
    
    Set m_cN = New cNeoCaption
    Call SelectSkinMain
    m_cN.Attach2 selForm, m_cSkin

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSkinMain: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub setSkinEditor(skinObject As cNeoCaption, conFiguration As cSkinConfiguration, selForm As Form)
On Error GoTo ErrorHandler
        
        Set skinObject = New cNeoCaption
        
        Set conFiguration = New cSkinConfiguration
        Call SelectSkinEditorOthers(conFiguration)
        skinObject.Attach2 selForm, conFiguration

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSkinEditor: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub SelectSkinMain()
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
      
         .ActiveMenuColor = vbWhite
         .ActiveMenuColorOver = &HE0E0E0
         
         
        
         .InActiveMenuColor = &H333333
         
         
         .MenuBackgroundColor = &H808080
         
         
         Set .MenuFont = sFont
         
         Set .Caption = frmComSkinFormEditor.picResource(0).Picture
         Set .Borders = frmComSkinFormEditor.picResource(1).Picture
         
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
         
         .TitleStartOffsetY = 7
         .BottomSizingBorderHeight = 2
         .TopSizingBorderHeight = 2
         
         .MenuStartOffsetX = -180
         .MenuStartOffsetY = 1
         .DrawTitle = True
     
   End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectSkinMain: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub


Public Sub SelectSkinEditorOthers(thisSkin As cSkinConfiguration)
On Error GoTo ErrorHandler

Dim sFont As New StdFont
   With thisSkin
    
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
         
         Set .Caption = frmComSkinFormEditor.pctEditorResource.Picture
         Set .Borders = frmComSkinFormEditor.pctEditorResource.Picture
         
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

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SelectSkinEditorOthers: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub


