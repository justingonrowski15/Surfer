VERSION 5.00
Object = "{6F714D43-E4EF-11D4-93EF-00D0D7032099}#7.1#0"; "amp3dj.ocx"
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Object = "{3E2E5A60-5763-11D5-A29B-F938E4C62136}#10.5#0"; "levelm.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{DB06EC30-01E1-485F-A3C7-CE80CA0D7D37}#2.0#0"; "xFXSlider.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{79480F84-9FA9-4FB0-9680-0A119244B50D}#4.0#0"; "asoedmms.ocx"
Object = "{27123249-919A-4812-9B63-E31EA49D3E38}#6.0#0"; "asrecmms.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{2EBF261C-FD36-46DA-8D79-010C5D8D7036}#2.2#0"; "MyCommandButton.ocx"
Begin VB.Form frm42RecEditor 
   BorderStyle     =   0  'None
   ClientHeight    =   9225
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   20160
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   Picture         =   "frm42RecEditor.frx":0000
   ScaleHeight     =   615
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1344
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox cntMiddleEffectMode 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   12960
      Picture         =   "frm42RecEditor.frx":17A82
      ScaleHeight     =   61
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   497
      TabIndex        =   55
      Top             =   1155
      Width           =   7455
      Begin AMP3DJLib.Amp3dj Amp3dj1 
         Height          =   720
         Left            =   6360
         TabIndex        =   113
         Top             =   0
         Width           =   720
         _Version        =   458753
         _ExtentX        =   1270
         _ExtentY        =   1270
         _StockProps     =   0
         UserData        =   0.1
      End
      Begin MyCommandButton.MyButton btnEffectMode 
         Height          =   885
         Index           =   0
         Left            =   2865
         TabIndex        =   120
         Top             =   60
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1561
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":18E25
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "Effektek"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         PictureDisabled =   "frm42RecEditor.frx":19503
         PictureOver     =   "frm42RecEditor.frx":1CF69
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin MyCommandButton.MyButton btnEffectMode 
         Height          =   885
         Index           =   1
         Left            =   4200
         TabIndex        =   121
         Top             =   60
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1561
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":209CF
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "Markerek"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         PictureDisabled =   "frm42RecEditor.frx":210AD
         PictureOver     =   "frm42RecEditor.frx":24B13
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin MyCommandButton.MyButton btnRecordMode 
         Height          =   885
         Index           =   0
         Left            =   120
         TabIndex        =   139
         Top             =   60
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1561
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":28579
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "új felvétel "
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         PictureDisabled =   "frm42RecEditor.frx":28C57
         PictureOver     =   "frm42RecEditor.frx":2C6BD
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin MyCommandButton.MyButton btnRecordMode 
         Height          =   885
         Index           =   1
         Left            =   1440
         TabIndex        =   140
         Top             =   60
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1561
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":30123
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   2
         TransparentColor=   13160660
         Caption         =   "felvétel  folytatása"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         PictureDisabled =   "frm42RecEditor.frx":30801
         PictureOver     =   "frm42RecEditor.frx":34267
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   3
      End
      Begin MSComctlLib.ImageList imlRecordMode 
         Left            =   0
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   84
         ImageHeight     =   59
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   2
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm42RecEditor.frx":37CCD
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm42RecEditor.frx":383AB
               Key             =   ""
            EndProperty
         EndProperty
      End
   End
   Begin VB.PictureBox pctQuestion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   1080
      Picture         =   "frm42RecEditor.frx":38C66
      ScaleHeight     =   113
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   548
      TabIndex        =   134
      Top             =   3240
      Visible         =   0   'False
      Width           =   8220
      Begin VB.TextBox txtNewFile 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   120
         OLEDropMode     =   1  'Manual
         TabIndex        =   138
         Top             =   960
         Width           =   5805
      End
      Begin AIFCmp1.asxPowerButton cmdCloseOK 
         Height          =   660
         Left            =   6120
         TabIndex        =   135
         TabStop         =   0   'False
         Top             =   120
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   1164
         BackColor       =   128
         BorderStyle     =   0
         Picture         =   "frm42RecEditor.frx":3E2CE
         Caption         =   "OK"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton cmdCloseCancel 
         Height          =   660
         Left            =   6120
         TabIndex        =   136
         TabStop         =   0   'False
         Top             =   840
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   1164
         BackColor       =   128
         BorderStyle     =   0
         Picture         =   "frm42RecEditor.frx":3E773
         Caption         =   "MÉGSEM"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin VB.Label lblQuestion 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "234 234 234 234 23423 "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1455
         Left            =   120
         TabIndex        =   137
         Top             =   120
         Width           =   5895
      End
   End
   Begin VB.PictureBox cntLeftHolder 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5055
      Left            =   -240
      Picture         =   "frm42RecEditor.frx":3EC18
      ScaleHeight     =   337
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   809
      TabIndex        =   0
      Top             =   2040
      Width           =   12135
      Begin VB.PictureBox pctEditorActivity 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   300
         Left            =   4560
         ScaleHeight     =   300
         ScaleWidth      =   2175
         TabIndex        =   2
         Top             =   1560
         Visible         =   0   'False
         Width           =   2175
         Begin VB.Label lblActivity 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "---------------------"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Left            =   120
            TabIndex        =   3
            Top             =   45
            Width           =   1935
         End
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H00403733&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4215
         Left            =   720
         OLEDropMode     =   1  'Manual
         ScaleHeight     =   281
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   724
         TabIndex        =   4
         Top             =   480
         Visible         =   0   'False
         Width           =   10860
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H00403733&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3435
         Left            =   720
         OLEDropMode     =   1  'Manual
         ScaleHeight     =   229
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   772
         TabIndex        =   1
         Top             =   480
         Visible         =   0   'False
         Width           =   11580
      End
   End
   Begin VB.PictureBox cntRightHolder 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      ForeColor       =   &H80000008&
      Height          =   4695
      Index           =   1
      Left            =   16560
      ScaleHeight     =   311
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   343
      TabIndex        =   15
      Top             =   8040
      Width           =   5175
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxCuePoints 
         Height          =   2895
         Left            =   120
         TabIndex        =   16
         Top             =   120
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   5106
         _Version        =   393216
         BackColor       =   8421504
         ForeColor       =   65535
         FixedCols       =   0
         BackColorFixed  =   4210752
         ForeColorFixed  =   16777215
         BackColorSel    =   14737632
         ForeColorSel    =   0
         BackColorBkg    =   8421504
         BackColorUnpopulated=   8421504
         ScrollTrack     =   -1  'True
         ScrollBars      =   2
         SelectionMode   =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin AIFCmp1.asxPowerButton cmdSelectMarkedSelection 
         Height          =   480
         Left            =   3840
         TabIndex        =   17
         ToolTipText     =   "Select In/Out [Shift + I + O]"
         Top             =   840
         Visible         =   0   'False
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   847
         FocusStyle      =   2
         BackColor       =   4210752
         ShadowDkColor   =   16777215
         BorderStyle     =   3
         Caption         =   "SELECT"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   65535
      End
      Begin AIFCmp1.asxPowerButton btnCuePoint_ZoomTo 
         Height          =   705
         Left            =   1560
         TabIndex        =   20
         TabStop         =   0   'False
         ToolTipText     =   "Zoom to selected marker"
         Top             =   3840
         Visible         =   0   'False
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   1244
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":42BBC
         Caption         =   "10"
         CaptionOffsetX  =   -10
         CaptionOffsetY  =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   65535
      End
      Begin AIFCmp1.asxPowerButton btnCuePoint_ClearAll 
         Height          =   705
         Left            =   120
         TabIndex        =   21
         TabStop         =   0   'False
         ToolTipText     =   "Clear all markers"
         Top             =   3840
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   1244
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":43167
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnCuePoint_ClearSelected 
         Height          =   705
         Left            =   840
         TabIndex        =   22
         TabStop         =   0   'False
         ToolTipText     =   "Clear selected marker"
         Top             =   3840
         Visible         =   0   'False
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   1244
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":4372B
         Caption         =   "10"
         CaptionOffsetX  =   -8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   65535
      End
      Begin AIFCmp1.asxPowerButton btnCuePoint_SelectThisAndNext 
         Height          =   705
         Left            =   2280
         TabIndex        =   23
         TabStop         =   0   'False
         ToolTipText     =   "Select this marker"
         Top             =   3840
         Visible         =   0   'False
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   1244
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":43C9D
         Caption         =   "10-11"
         CaptionOffsetY  =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   65535
      End
   End
   Begin VB.PictureBox cntRightHolder 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      ForeColor       =   &H80000008&
      Height          =   4815
      Index           =   2
      Left            =   13920
      ScaleHeight     =   319
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   343
      TabIndex        =   18
      Top             =   8040
      Width           =   5175
      Begin VB.TextBox txtLogEvents 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         ForeColor       =   &H0080FFFF&
         Height          =   4695
         Left            =   3360
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   19
         Top             =   1560
         Width           =   5100
      End
   End
   Begin VB.PictureBox cntTopControls 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1155
      Left            =   0
      OLEDropMode     =   1  'Manual
      Picture         =   "frm42RecEditor.frx":4418F
      ScaleHeight     =   77
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1369
      TabIndex        =   8
      Top             =   0
      Width           =   20535
      Begin VB.TextBox txtVoiceTitle 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   300
         OLEDropMode     =   1  'Manual
         TabIndex        =   54
         Top             =   510
         Width           =   6045
      End
      Begin VB.PictureBox cntTopButtons 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1200
         Left            =   6480
         Picture         =   "frm42RecEditor.frx":4780C
         ScaleHeight     =   80
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   1400
         TabIndex        =   31
         Top             =   0
         Width           =   21000
         Begin VB.Timer tmrPause 
            Enabled         =   0   'False
            Interval        =   300
            Left            =   12600
            Top             =   0
         End
         Begin AIFCmp1.asxPowerButton cmdImport 
            Height          =   675
            Left            =   930
            TabIndex        =   32
            TabStop         =   0   'False
            ToolTipText     =   "Import"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":536F0
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditCut 
            Height          =   675
            Left            =   1620
            TabIndex        =   33
            TabStop         =   0   'False
            ToolTipText     =   "Cut [Ctrl + X]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":53F58
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditCopy 
            Height          =   675
            Left            =   2310
            TabIndex        =   34
            TabStop         =   0   'False
            ToolTipText     =   "Copy [Ctrl + C]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":5474B
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditPasteInsert 
            Height          =   675
            Left            =   3000
            TabIndex        =   35
            TabStop         =   0   'False
            ToolTipText     =   "Paste [Ctrl + V]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":54E7F
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditUndo 
            Height          =   675
            Left            =   3690
            TabIndex        =   36
            TabStop         =   0   'False
            ToolTipText     =   "Undo [Ctrl + Z]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":5574D
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdNew 
            Height          =   675
            Left            =   225
            TabIndex        =   37
            TabStop         =   0   'False
            ToolTipText     =   "New"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":55EED
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnSaveThisName 
            Height          =   675
            Left            =   4380
            TabIndex        =   38
            TabStop         =   0   'False
            ToolTipText     =   "Save [Ctrl + S]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":565FA
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnExportSound 
            Height          =   675
            Left            =   5070
            TabIndex        =   39
            TabStop         =   0   'False
            ToolTipText     =   "Export"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":56D53
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnSaveSelectionToNew 
            Height          =   675
            Left            =   5760
            TabIndex        =   40
            TabStop         =   0   'False
            ToolTipText     =   "To New file"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":57513
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditZoomIn 
            Height          =   675
            Left            =   6450
            TabIndex        =   41
            TabStop         =   0   'False
            ToolTipText     =   "Zoom In [Ctrl + Up]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":57DF2
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditZoomOut 
            Height          =   675
            Left            =   7140
            TabIndex        =   42
            TabStop         =   0   'False
            ToolTipText     =   "Zoom Out [Ctrl + Down]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":5858D
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdOK 
            Height          =   675
            Left            =   9885
            TabIndex        =   43
            TabStop         =   0   'False
            ToolTipText     =   "OK [Esc]"
            Top             =   -120
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":58D1E
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnSelectAll 
            Height          =   675
            Left            =   11955
            TabIndex        =   99
            TabStop         =   0   'False
            ToolTipText     =   "Select All [Ctrl + A]"
            Top             =   0
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":59580
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditZoomToAll 
            Height          =   675
            Left            =   11265
            TabIndex        =   100
            TabStop         =   0   'False
            ToolTipText     =   "Zoom to all"
            Top             =   0
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":59A37
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton cmdEditZoomToSelection 
            Height          =   675
            Left            =   10575
            TabIndex        =   101
            TabStop         =   0   'False
            ToolTipText     =   "Zoom to selection"
            Top             =   0
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":59ECC
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnZoomTo 
            Height          =   675
            Left            =   7815
            TabIndex        =   102
            TabStop         =   0   'False
            Top             =   0
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":5A391
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnClear 
            Height          =   675
            Left            =   8505
            TabIndex        =   103
            TabStop         =   0   'False
            ToolTipText     =   "Deselect"
            Top             =   0
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":5A81D
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnClearAll 
            Height          =   675
            Left            =   9195
            TabIndex        =   104
            TabStop         =   0   'False
            Top             =   0
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   1191
            FocusStyle      =   2
            HighlightColor  =   4210752
            HighlightDkColor=   4210752
            ShadowColor     =   4210752
            ShadowDkColor   =   4210752
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":5AC8B
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin ACTIVESOUNDRECORDERLib.ActiveSoundRecorder ActiveSoundRecorder2 
         Height          =   720
         Left            =   19800
         TabIndex        =   27
         Top             =   240
         Width           =   720
         _Version        =   393216
         _ExtentX        =   1270
         _ExtentY        =   1270
         _StockProps     =   0
      End
      Begin ACTIVESOUNDRECORDERLib.ActiveSoundRecorder ActiveSoundRecorder1 
         Height          =   720
         Left            =   19440
         TabIndex        =   26
         Top             =   600
         Width           =   720
         _Version        =   393216
         _ExtentX        =   1270
         _ExtentY        =   1270
         _StockProps     =   0
      End
      Begin ACTIVESOUNDEDITORLib.ActiveSoundEditor ActiveSoundEditor1 
         Height          =   720
         Left            =   19320
         TabIndex        =   25
         Top             =   0
         Width           =   720
         _Version        =   262144
         _ExtentX        =   1270
         _ExtentY        =   1270
         _StockProps     =   0
      End
      Begin VB.Timer TimerRecordingDone 
         Enabled         =   0   'False
         Interval        =   100
         Left            =   18600
         Top             =   0
      End
      Begin VB.Timer tmrMain 
         Interval        =   100
         Left            =   18840
         Top             =   0
      End
      Begin VB.Timer TimerDisplayWaveform 
         Enabled         =   0   'False
         Interval        =   100
         Left            =   18840
         Top             =   240
      End
      Begin VB.Timer TimerReload 
         Enabled         =   0   'False
         Interval        =   100
         Left            =   18600
         Top             =   120
      End
      Begin VB.Timer tmrReduceToRange 
         Interval        =   1000
         Left            =   18840
         Top             =   480
      End
      Begin VB.Timer tmrTeasers 
         Enabled         =   0   'False
         Interval        =   2000
         Left            =   18600
         Top             =   240
      End
      Begin AIFCmp1.asxPowerButton btnSaveToRadio 
         Height          =   255
         Index           =   3
         Left            =   11880
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   450
         BorderStyle     =   3
         Caption         =   "radio3"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnSaveToRadio 
         Height          =   255
         Index           =   2
         Left            =   11760
         TabIndex        =   10
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   450
         BorderStyle     =   3
         Caption         =   "radio3"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnSaveToRadio 
         Height          =   255
         Index           =   1
         Left            =   11760
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   600
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   450
         BorderStyle     =   3
         Caption         =   "radio2"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnSaveToRadio 
         Height          =   255
         Index           =   0
         Left            =   11760
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   480
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   450
         BorderStyle     =   3
         Caption         =   "radio1"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComDlg.CommonDialog dlgCommonDialog 
         Left            =   14520
         Top             =   1200
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label lblVoiceCategory 
         BackStyle       =   0  'Transparent
         Caption         =   "(Kategória: minden voice)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FF00&
         Height          =   255
         Left            =   1680
         TabIndex        =   24
         Top             =   120
         Width           =   4695
      End
      Begin VB.Label lblVoiceTitle 
         BackStyle       =   0  'Transparent
         Caption         =   "Hanganyag címe"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   120
         Width           =   1815
      End
      Begin VB.Image imgTopTitle 
         Height          =   975
         Left            =   195
         Picture         =   "frm42RecEditor.frx":5B156
         Stretch         =   -1  'True
         Top             =   90
         Width           =   6255
      End
   End
   Begin VB.PictureBox cntPeekHolder 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   5055
      Left            =   12000
      Picture         =   "frm42RecEditor.frx":5D1EC
      ScaleHeight     =   337
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   66
      TabIndex        =   7
      Top             =   1920
      Width           =   990
      Begin levelm.LevelMeter LevelMeter2 
         Height          =   4500
         Left            =   435
         Top             =   360
         Width           =   165
         _ExtentX        =   291
         _ExtentY        =   7938
         Level           =   1
         MidColor        =   65280
         HiLevel         =   94
         MidLevel        =   87
         Border          =   0   'False
         Horizontal      =   0   'False
         Reverse         =   0   'False
         PeakDelay       =   500
         Gradient        =   0   'False
         Solid           =   0   'False
      End
      Begin levelm.LevelMeter LevelMeter1 
         Height          =   4500
         Left            =   240
         Top             =   360
         Width           =   165
         _ExtentX        =   291
         _ExtentY        =   7938
         Level           =   1
         MidColor        =   65280
         HiLevel         =   94
         MidLevel        =   87
         Border          =   0   'False
         Horizontal      =   0   'False
         Reverse         =   0   'False
         PeakDelay       =   500
         Gradient        =   0   'False
         Solid           =   0   'False
      End
      Begin xFXSlider.ucSlider sldInputLevel 
         Height          =   4305
         Left            =   720
         TabIndex        =   14
         Top             =   360
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   7594
         Orientation     =   0
         TickFrequency   =   5
         BackColor       =   4208435
         HighlightColor  =   4208435
         HighlightColorEnd=   4208435
         HighlightPaintMode=   1
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         UseCustomKnob   =   -1  'True
         CustomKnobImage =   "frm42RecEditor.frx":5F3A0
         CustomSelKnobImage=   "frm42RecEditor.frx":5F662
      End
   End
   Begin VB.PictureBox cntRightHolder 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7215
      Index           =   0
      Left            =   12960
      Picture         =   "frm42RecEditor.frx":5F924
      ScaleHeight     =   481
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   505
      TabIndex        =   5
      Top             =   2040
      Width           =   7575
      Begin MyCommandButton.MyButton btnEffect 
         Height          =   690
         Index           =   0
         Left            =   240
         TabIndex        =   133
         Top             =   360
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1217
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":61F87
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "Effektek"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         PictureDisabled =   "frm42RecEditor.frx":625F7
         PictureOver     =   "frm42RecEditor.frx":65501
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin MSComctlLib.ImageList imlEffect 
         Left            =   5160
         Top             =   1080
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   86
         ImageHeight     =   46
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   2
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm42RecEditor.frx":6840B
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm42RecEditor.frx":68A7B
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin MyCommandButton.MyButton btnEffect 
         Height          =   690
         Index           =   1
         Left            =   1560
         TabIndex        =   122
         Top             =   360
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1217
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":69353
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "Effektek"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         PictureDisabled =   "frm42RecEditor.frx":699C3
         PictureOver     =   "frm42RecEditor.frx":6C8CD
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin MyCommandButton.MyButton btnEffect 
         Height          =   690
         Index           =   2
         Left            =   2880
         TabIndex        =   123
         Top             =   360
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1217
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":6F7D7
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "Effektek"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         ForeColorOver   =   0
         ForeColorFocus  =   0
         ForeColorDown   =   0
         PictureDisabled =   "frm42RecEditor.frx":6FE47
         PictureOver     =   "frm42RecEditor.frx":72D51
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin MyCommandButton.MyButton btnEffect 
         Height          =   690
         Index           =   3
         Left            =   4200
         TabIndex        =   124
         Top             =   360
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   1217
         BackColor       =   14540253
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   7
         Picture         =   "frm42RecEditor.frx":75C5B
         BackColorDown   =   15716760
         BackColorOver   =   16639678
         BackColorFocus  =   14540253
         BackColorDisabled=   14540253
         BorderColor     =   7368816
         BorderDrawEvent =   1
         TransparentColor=   13160660
         Caption         =   "Effektek"
         CaptionEffect   =   1
         CaptionEffectEvent=   0
         CaptionPosition =   4
         Depth           =   1
         ForeColorDisabled=   -2147483629
         ForeColorOver   =   0
         ForeColorFocus  =   0
         ForeColorDown   =   0
         PictureDisabled =   "frm42RecEditor.frx":762CB
         PictureOver     =   "frm42RecEditor.frx":791D5
         PictureAlignment=   4
         PictureStretch  =   -1  'True
         PictureOverEffect=   2
         GradientType    =   2
      End
      Begin VB.PictureBox cntEffContainer 
         Appearance      =   0  'Flat
         BackColor       =   &H00000040&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4215
         Index           =   0
         Left            =   1680
         ScaleHeight     =   281
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   337
         TabIndex        =   56
         Top             =   1080
         Width           =   5055
         Begin VB.PictureBox pctDjVu 
            Height          =   375
            Left            =   4440
            ScaleHeight     =   315
            ScaleWidth      =   315
            TabIndex        =   119
            Top             =   2160
            Visible         =   0   'False
            Width           =   375
         End
         Begin AIFCmp1.asxPowerButton asxVolumePercent 
            Height          =   330
            Index           =   1
            Left            =   120
            TabIndex        =   114
            Top             =   720
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            FocusStyle      =   2
            BackColor       =   0
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":7C0DF
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin VB.TextBox txtUserVolume 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1038
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   720
            TabIndex        =   112
            Text            =   "0"
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtEff_Volume 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   2
            Left            =   3960
            Locked          =   -1  'True
            TabIndex        =   111
            Text            =   "100"
            Top             =   3720
            Visible         =   0   'False
            Width           =   570
         End
         Begin MSComctlLib.ImageList imlToLock 
            Left            =   4200
            Top             =   3240
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            ImageWidth      =   85
            ImageHeight     =   38
            MaskColor       =   12632256
            _Version        =   393216
            BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
               NumListImages   =   2
               BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42RecEditor.frx":7C24C
                  Key             =   ""
               EndProperty
               BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42RecEditor.frx":7CD13
                  Key             =   ""
               EndProperty
            EndProperty
         End
         Begin VB.TextBox txtInputVolume 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1800
            TabIndex        =   105
            Top             =   1800
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Check1"
            Height          =   375
            Left            =   4320
            TabIndex        =   98
            Top             =   2880
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox TextNormalizeAbove 
            Enabled         =   0   'False
            Height          =   285
            Left            =   4320
            TabIndex        =   68
            Text            =   "99"
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox TextNormalizeTarget 
            Enabled         =   0   'False
            Height          =   285
            Left            =   4440
            TabIndex        =   59
            Text            =   "98"
            Top             =   1800
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox TextNormalizeBelow 
            Enabled         =   0   'False
            Height          =   285
            Left            =   4320
            TabIndex        =   58
            Text            =   "85"
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtEff_Volume 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   1
            Left            =   4440
            Locked          =   -1  'True
            TabIndex        =   57
            Text            =   "100"
            Top             =   3600
            Visible         =   0   'False
            Width           =   570
         End
         Begin AIFCmp1.asxPowerButton cmdEffects_Volume 
            Height          =   510
            Left            =   4320
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   1200
            Visible         =   0   'False
            Width           =   510
            _ExtentX        =   900
            _ExtentY        =   900
            FocusStyle      =   2
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":7D970
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin xFXSlider.ucSlider sldVolume_Left 
            Height          =   2610
            Left            =   240
            TabIndex        =   61
            Top             =   1170
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   4604
            Orientation     =   0
            Max             =   400
            Value           =   300
            TickFrequency   =   20
            SmallChange     =   1
            LargeChange     =   5
            BackColor       =   4208435
            HighlightColor  =   4208435
            HighlightColorEnd=   4208435
            HighlightStyle  =   0
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":7DE15
            CustomSelKnobImage=   "frm42RecEditor.frx":7E0D7
         End
         Begin xFXSlider.ucSlider sldNormalize1 
            Height          =   2490
            Left            =   2400
            TabIndex        =   62
            Top             =   1245
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   4392
            Orientation     =   0
            Value           =   100
            TickFrequency   =   5
            SmallChange     =   1
            LargeChange     =   5
            BackColor       =   4208435
            HighlightColor  =   4208435
            HighlightColorEnd=   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":7E399
            CustomSelKnobImage=   "frm42RecEditor.frx":7E65B
         End
         Begin xFXSlider.ucSlider sldNormalize2 
            Height          =   2505
            Left            =   3120
            TabIndex        =   63
            Top             =   1200
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   4419
            Orientation     =   0
            Value           =   100
            TickFrequency   =   5
            SmallChange     =   1
            LargeChange     =   5
            BackColor       =   4208435
            HighlightColor  =   4208435
            HighlightColorEnd=   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":7E91D
            CustomSelKnobImage=   "frm42RecEditor.frx":7EBDF
         End
         Begin xFXSlider.ucSlider sldNormalize3 
            Height          =   2505
            Left            =   3840
            TabIndex        =   64
            Top             =   1200
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   4419
            Orientation     =   0
            Value           =   100
            TickFrequency   =   5
            SmallChange     =   1
            LargeChange     =   5
            BackColor       =   4208435
            HighlightColor  =   4208435
            HighlightColorEnd=   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":7EEA1
            CustomSelKnobImage=   "frm42RecEditor.frx":7F163
         End
         Begin xFXSlider.ucSlider sldVolume_Right 
            Height          =   2610
            Left            =   1440
            TabIndex        =   65
            Top             =   1170
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   4604
            Orientation     =   0
            Max             =   400
            Value           =   300
            TickFrequency   =   20
            SmallChange     =   1
            LargeChange     =   5
            BackColor       =   4208435
            HighlightColor  =   4208435
            HighlightColorEnd=   4208435
            HighlightStyle  =   0
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":7F425
            CustomSelKnobImage=   "frm42RecEditor.frx":7F6E7
         End
         Begin AIFCmp1.asxPowerButton asxVolumePercent 
            Height          =   330
            Index           =   2
            Left            =   1305
            TabIndex        =   115
            Top             =   720
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            FocusStyle      =   2
            BackColor       =   0
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":7F9A9
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton asxPanel1 
            Height          =   330
            Left            =   2250
            TabIndex        =   116
            Top             =   720
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            FocusStyle      =   2
            BackColor       =   0
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":7FB16
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton asxPanel2 
            Height          =   330
            Left            =   2970
            TabIndex        =   117
            Top             =   720
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            FocusStyle      =   2
            BackColor       =   0
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":7FC83
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton asxPanel3 
            Height          =   330
            Left            =   3720
            TabIndex        =   118
            Top             =   720
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            FocusStyle      =   2
            BackColor       =   0
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":7FDF0
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin levelm.LevelMeter LevelMeter4 
            Height          =   1995
            Left            =   1035
            Top             =   1320
            Width           =   165
            _ExtentX        =   291
            _ExtentY        =   3519
            Level           =   1
            MidColor        =   65280
            HiLevel         =   94
            MidLevel        =   87
            Border          =   0   'False
            Horizontal      =   0   'False
            Reverse         =   0   'False
            PeakDelay       =   500
            Gradient        =   0   'False
            Solid           =   0   'False
         End
         Begin levelm.LevelMeter LevelMeter3 
            Height          =   1995
            Left            =   840
            Top             =   1320
            Width           =   165
            _ExtentX        =   291
            _ExtentY        =   3519
            Level           =   1
            MidColor        =   65280
            HiLevel         =   94
            MidLevel        =   87
            Border          =   0   'False
            Horizontal      =   0   'False
            Reverse         =   0   'False
            PeakDelay       =   500
            Gradient        =   0   'False
            Solid           =   0   'False
         End
         Begin MyCommandButton.MyButton cmdEffects_Normalize 
            Height          =   450
            Left            =   2280
            TabIndex        =   125
            Top             =   210
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   794
            BackColor       =   14540253
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   12.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Appearance      =   7
            Picture         =   "frm42RecEditor.frx":7FF5D
            BackColorDown   =   15716760
            BackColorOver   =   16639678
            BackColorFocus  =   14540253
            BackColorDisabled=   14540253
            BorderColor     =   7368816
            BorderDrawEvent =   1
            TransparentColor=   13160660
            Caption         =   "Normalizál"
            CaptionEffect   =   1
            CaptionEffectEvent=   0
            CaptionPosition =   4
            Depth           =   1
            ForeColorDisabled=   -2147483629
            PictureDisabled =   "frm42RecEditor.frx":805CD
            PictureOver     =   "frm42RecEditor.frx":834D7
            PictureAlignment=   4
            PictureStretch  =   -1  'True
            PictureOverEffect=   2
            GradientType    =   2
         End
         Begin VB.Image imgToLock 
            Appearance      =   0  'Flat
            Height          =   570
            Left            =   360
            Picture         =   "frm42RecEditor.frx":863E1
            Top             =   120
            Width           =   1275
         End
         Begin VB.Label lblNormalize 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Normalizálás"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0080FFFF&
            Height          =   255
            Left            =   2400
            TabIndex        =   67
            Top             =   3840
            Width           =   1695
         End
         Begin VB.Label lblVolume 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Hangerõ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0080FFFF&
            Height          =   255
            Left            =   240
            TabIndex        =   66
            Top             =   3840
            Width           =   1455
         End
      End
      Begin VB.PictureBox cntEffContainer 
         Appearance      =   0  'Flat
         BackColor       =   &H00004080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4335
         Index           =   2
         Left            =   480
         ScaleHeight     =   289
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   409
         TabIndex        =   69
         Top             =   2760
         Width           =   6135
         Begin VB.ComboBox ComboPresets 
            Appearance      =   0  'Flat
            BackColor       =   &H00403733&
            ForeColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   840
            Style           =   2  'Dropdown List
            TabIndex        =   70
            Top             =   2520
            Width           =   2295
         End
         Begin xFXSlider.ucSlider Slider170Hz 
            Height          =   2265
            Left            =   645
            TabIndex        =   71
            Top             =   120
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "170Hz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":8702E
            CustomSelKnobImage=   "frm42RecEditor.frx":872F0
         End
         Begin xFXSlider.ucSlider Slider310Hz 
            Height          =   2265
            Left            =   1035
            TabIndex        =   72
            Top             =   120
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "310Hz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":875B2
            CustomSelKnobImage=   "frm42RecEditor.frx":87874
         End
         Begin xFXSlider.ucSlider Slider600Hz 
            Height          =   2265
            Left            =   1440
            TabIndex        =   73
            Top             =   120
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionForeColor=   8454143
            Caption         =   "600Hz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":87B36
            CustomSelKnobImage=   "frm42RecEditor.frx":87DF8
         End
         Begin xFXSlider.ucSlider Slider1000Hz 
            Height          =   2265
            Left            =   1845
            TabIndex        =   74
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "1 Khz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":880BA
            CustomSelKnobImage=   "frm42RecEditor.frx":8837C
         End
         Begin xFXSlider.ucSlider Slider3000Hz 
            Height          =   2265
            Left            =   2235
            TabIndex        =   75
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "3khz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":8863E
            CustomSelKnobImage=   "frm42RecEditor.frx":88900
         End
         Begin xFXSlider.ucSlider Slider6000Hz 
            Height          =   2265
            Left            =   2640
            TabIndex        =   76
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "6khz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":88BC2
            CustomSelKnobImage=   "frm42RecEditor.frx":88E84
         End
         Begin xFXSlider.ucSlider Slider12000Hz 
            Height          =   2265
            Left            =   3045
            TabIndex        =   77
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "12khz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":89146
            CustomSelKnobImage=   "frm42RecEditor.frx":89408
         End
         Begin xFXSlider.ucSlider Slider14000Hz 
            Height          =   2265
            Left            =   3435
            TabIndex        =   78
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "14khz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":896CA
            CustomSelKnobImage=   "frm42RecEditor.frx":8998C
         End
         Begin xFXSlider.ucSlider Slider16000Hz 
            Height          =   2265
            Left            =   3840
            TabIndex        =   79
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "16khz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":89C4E
            CustomSelKnobImage=   "frm42RecEditor.frx":89F10
         End
         Begin xFXSlider.ucSlider Slider80Hz 
            Height          =   2265
            Left            =   240
            TabIndex        =   80
            Top             =   120
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3995
            Orientation     =   0
            Max             =   3000
            TickFrequency   =   200
            SmallChange     =   1
            LargeChange     =   4
            BackColor       =   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionVisible  =   -1  'True
            CaptionPosition =   2
            CaptionForeColor=   8454143
            Caption         =   "80Hz"
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":8A1D2
            CustomSelKnobImage=   "frm42RecEditor.frx":8A494
         End
         Begin MyCommandButton.MyButton cmdEffects_Equalizer 
            Height          =   405
            Left            =   3240
            TabIndex        =   127
            Top             =   2490
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   714
            BackColor       =   14540253
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   12.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Appearance      =   7
            Picture         =   "frm42RecEditor.frx":8A756
            BackColorDown   =   15716760
            BackColorOver   =   16639678
            BackColorFocus  =   14540253
            BackColorDisabled=   14540253
            BorderColor     =   7368816
            BorderDrawEvent =   1
            TransparentColor=   13160660
            Caption         =   "OK"
            CaptionEffect   =   1
            CaptionEffectEvent=   0
            CaptionPosition =   4
            Depth           =   1
            ForeColorDisabled=   -2147483629
            PictureDisabled =   "frm42RecEditor.frx":8A9D1
            PictureOver     =   "frm42RecEditor.frx":8C22F
            PictureAlignment=   4
            PictureOverEffect=   2
            GradientType    =   2
         End
         Begin VB.Label lblEqPresets 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "presetek"
            ForeColor       =   &H00C0FFFF&
            Height          =   255
            Left            =   0
            TabIndex        =   81
            Top             =   2595
            Width           =   735
         End
      End
      Begin VB.PictureBox cntEffContainer 
         Appearance      =   0  'Flat
         BackColor       =   &H00404000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3615
         Index           =   1
         Left            =   480
         ScaleHeight     =   241
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   361
         TabIndex        =   87
         Top             =   840
         Width           =   5415
         Begin VB.TextBox txtEff_RemoveSilence_MinLenght 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1200
            TabIndex        =   90
            Text            =   "5000"
            Top             =   1995
            Width           =   810
         End
         Begin VB.TextBox txtEff_RemoveSilence_Treshold 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1200
            TabIndex        =   89
            Text            =   "10"
            Top             =   1590
            Width           =   810
         End
         Begin VB.TextBox txtEff_InsertSilence 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   240
            TabIndex        =   88
            Text            =   "5000"
            Top             =   510
            Width           =   810
         End
         Begin MyCommandButton.MyButton cmdEffects_InsertSilence 
            Height          =   405
            Left            =   1800
            TabIndex        =   126
            Top             =   480
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   714
            BackColor       =   14540253
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   12.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Appearance      =   7
            Picture         =   "frm42RecEditor.frx":8DA8D
            BackColorDown   =   15716760
            BackColorOver   =   16639678
            BackColorFocus  =   14540253
            BackColorDisabled=   14540253
            BorderColor     =   7368816
            BorderDrawEvent =   1
            TransparentColor=   13160660
            Caption         =   "OK"
            CaptionEffect   =   1
            CaptionEffectEvent=   0
            CaptionPosition =   4
            Depth           =   1
            ForeColorDisabled=   -2147483629
            PictureDisabled =   "frm42RecEditor.frx":8DD08
            PictureOver     =   "frm42RecEditor.frx":8F566
            PictureAlignment=   4
            PictureOverEffect=   2
            GradientType    =   2
         End
         Begin MyCommandButton.MyButton cmdEffects_RemoveSilence 
            Height          =   405
            Left            =   2880
            TabIndex        =   128
            Top             =   1920
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   714
            BackColor       =   14540253
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   12.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Appearance      =   7
            Picture         =   "frm42RecEditor.frx":90DC4
            BackColorDown   =   15716760
            BackColorOver   =   16639678
            BackColorFocus  =   14540253
            BackColorDisabled=   14540253
            BorderColor     =   7368816
            BorderDrawEvent =   1
            TransparentColor=   13160660
            Caption         =   "OK"
            CaptionEffect   =   1
            CaptionEffectEvent=   0
            CaptionPosition =   4
            Depth           =   1
            ForeColorDisabled=   -2147483629
            PictureDisabled =   "frm42RecEditor.frx":9103F
            PictureOver     =   "frm42RecEditor.frx":9289D
            PictureAlignment=   4
            PictureOverEffect=   2
            GradientType    =   2
         End
         Begin VB.Label lblSilence_Volume 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "hangerõ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   0
            TabIndex        =   97
            Top             =   1665
            Width           =   1095
         End
         Begin VB.Label Label6 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "(1-100)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   2040
            TabIndex        =   96
            Top             =   1680
            Width           =   735
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "ms"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   2130
            TabIndex        =   95
            Top             =   2070
            Width           =   300
         End
         Begin VB.Label lblSilence_MinLength 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "min. hossz"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   0
            TabIndex        =   94
            Top             =   2070
            Width           =   1095
         End
         Begin VB.Label lblSilence_Trim 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Szünet törlése"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0080FFFF&
            Height          =   210
            Left            =   360
            TabIndex        =   93
            Top             =   1230
            Width           =   2655
         End
         Begin VB.Label lblSilence 
            BackStyle       =   0  'Transparent
            Caption         =   "Szünet beszúrása"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0080FFFF&
            Height          =   255
            Left            =   240
            TabIndex        =   92
            Top             =   120
            Width           =   2655
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "ms"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   1155
            TabIndex        =   91
            Top             =   555
            Width           =   300
         End
      End
      Begin VB.PictureBox cntEffContainer 
         Appearance      =   0  'Flat
         BackColor       =   &H00004000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3255
         Index           =   3
         Left            =   2280
         ScaleHeight     =   217
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   377
         TabIndex        =   82
         Top             =   1080
         Width           =   5655
         Begin MSMask.MaskEdBox mboTempoLengthAfter 
            Height          =   330
            Left            =   1200
            TabIndex        =   108
            Top             =   1560
            Visible         =   0   'False
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            PromptInclude   =   0   'False
            MaxLength       =   12
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "hh:mm:ss:fff"
            Mask            =   "##:##:##:###"
            PromptChar      =   "_"
         End
         Begin AIFCmp1.asxPanel asxTempoPercent 
            Height          =   330
            Left            =   240
            Top             =   120
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   582
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":940FB
            BackColor       =   0
            Caption         =   "100%"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PictureAlignment=   3
         End
         Begin VB.TextBox txtTempoLengthAfter 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00000000&
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "HH:mm:ss"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1038
               SubFormatType   =   4
            EndProperty
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   1200
            Locked          =   -1  'True
            TabIndex        =   109
            Text            =   "00:00:00.000"
            Top             =   1560
            Width           =   1335
         End
         Begin VB.TextBox txtTempoLengthNow 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00000000&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   1200
            TabIndex        =   106
            Text            =   "00:00:00.000"
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox txtEff_TempoPercentage 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3720
            Locked          =   -1  'True
            TabIndex        =   83
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin xFXSlider.ucSlider sldTempo 
            Height          =   2145
            Left            =   360
            TabIndex        =   84
            Top             =   600
            Width           =   330
            _ExtentX        =   582
            _ExtentY        =   3784
            Orientation     =   0
            Max             =   20000
            Value           =   10000
            TickFrequency   =   800
            SmallChange     =   1
            LargeChange     =   5
            BackColor       =   4208435
            HighlightColor  =   4208435
            HighlightColorEnd=   4208435
            HighlightPaintMode=   1
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            UseCustomKnob   =   -1  'True
            CustomKnobImage =   "frm42RecEditor.frx":94268
            CustomSelKnobImage=   "frm42RecEditor.frx":9452A
         End
         Begin AIFCmp1.asxPowerButton cmdEffects_TempoChange 
            Height          =   510
            Left            =   1320
            TabIndex        =   85
            TabStop         =   0   'False
            Top             =   2160
            Visible         =   0   'False
            Width           =   510
            _ExtentX        =   900
            _ExtentY        =   900
            FocusStyle      =   2
            BorderStyle     =   0
            Picture         =   "frm42RecEditor.frx":947EC
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblTempo_NeededLength 
            BackStyle       =   0  'Transparent
            Caption         =   "Szükséges hossz:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   1200
            TabIndex        =   110
            Top             =   1320
            Width           =   1815
         End
         Begin VB.Label lblTempo_CurrentLength 
            BackStyle       =   0  'Transparent
            Caption         =   "Jelenlegi hossz:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   1200
            TabIndex        =   107
            Top             =   480
            Width           =   2295
         End
         Begin VB.Label lblTempo_Adjust 
            BackStyle       =   0  'Transparent
            Caption         =   "Tempó változtatása"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0080FFFF&
            Height          =   255
            Left            =   1200
            TabIndex        =   86
            Top             =   120
            Width           =   1935
         End
      End
   End
   Begin VB.PictureBox pctLeft 
      Height          =   375
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   435
      TabIndex        =   6
      Top             =   0
      Width           =   495
   End
   Begin CCRProgressBar6.ccrpProgressBar pgbVoiceEditor 
      Height          =   345
      Left            =   9120
      Top             =   7200
      Visible         =   0   'False
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   609
      AutoCaption     =   1
      BackColor       =   4210752
      Caption         =   "0%"
      FillColor       =   16777152
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IncrementSize   =   1
      Smooth          =   -1  'True
   End
   Begin VB.PictureBox cntMainButtons 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   -1500
      Picture         =   "frm42RecEditor.frx":94C91
      ScaleHeight     =   61
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1601
      TabIndex        =   28
      Top             =   1155
      Width           =   24015
      Begin VB.PictureBox cntMainButtonsPartTime 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   975
         Left            =   7380
         Picture         =   "frm42RecEditor.frx":99AA8
         ScaleHeight     =   975
         ScaleWidth      =   4080
         TabIndex        =   147
         Top             =   0
         Width           =   4080
         Begin AIFCmp1.asxFontLabel lblPosition 
            Height          =   630
            Left            =   360
            TabIndex        =   148
            Top             =   120
            Width           =   3465
            _ExtentX        =   6112
            _ExtentY        =   1111
            BackColor       =   0
            TextColor       =   14137600
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   32.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Delimiter       =   ""
            BackStyle       =   0
         End
      End
      Begin VB.PictureBox cntMainButtonsPart2 
         BorderStyle     =   0  'None
         Height          =   975
         Left            =   17280
         Picture         =   "frm42RecEditor.frx":9A5D0
         ScaleHeight     =   65
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   161
         TabIndex        =   144
         Top             =   0
         Width           =   2415
         Begin AIFCmp1.asxFontLabel lblSelection 
            Height          =   345
            Index           =   2
            Left            =   270
            TabIndex        =   145
            Top             =   120
            Width           =   1860
            _ExtentX        =   3281
            _ExtentY        =   609
            BackColor       =   0
            TextColor       =   14137600
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Delimiter       =   ""
            BackStyle       =   0
         End
         Begin AIFCmp1.asxFontLabel lblSelection 
            Height          =   345
            Index           =   3
            Left            =   270
            TabIndex        =   146
            Top             =   480
            Width           =   1860
            _ExtentX        =   3281
            _ExtentY        =   609
            BackColor       =   0
            TextColor       =   14137600
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Delimiter       =   ""
            BackStyle       =   0
         End
      End
      Begin VB.PictureBox cntMainButtonsPart1 
         BorderStyle     =   0  'None
         Height          =   975
         Left            =   13080
         Picture         =   "frm42RecEditor.frx":9AF38
         ScaleHeight     =   65
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   161
         TabIndex        =   141
         Top             =   0
         Width           =   2415
         Begin AIFCmp1.asxFontLabel lblSelection 
            Height          =   345
            Index           =   0
            Left            =   255
            TabIndex        =   142
            Top             =   120
            Width           =   1860
            _ExtentX        =   3281
            _ExtentY        =   609
            BackColor       =   0
            TextColor       =   14137600
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Delimiter       =   ""
            BackStyle       =   0
         End
         Begin AIFCmp1.asxFontLabel lblSelection 
            Height          =   345
            Index           =   1
            Left            =   255
            TabIndex        =   143
            Top             =   480
            Width           =   1860
            _ExtentX        =   3281
            _ExtentY        =   609
            BackColor       =   0
            TextColor       =   14137600
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Delimiter       =   ""
            BackStyle       =   0
         End
      End
      Begin CCRProgressBar6.ccrpProgressBar pgbTeasers 
         Height          =   345
         Left            =   10320
         Top             =   720
         Visible         =   0   'False
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   609
         AutoCaption     =   1
         BackColor       =   16777152
         Caption         =   "0%"
         FillColor       =   4210752
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Smooth          =   -1  'True
      End
      Begin VB.OptionButton optRecMode 
         BackColor       =   &H00404040&
         Caption         =   "Option1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   6960
         TabIndex        =   30
         Top             =   960
         Width           =   2415
      End
      Begin VB.OptionButton optRecMode 
         BackColor       =   &H00404040&
         Caption         =   "Option1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   6960
         TabIndex        =   29
         Top             =   1200
         Width           =   2775
      End
      Begin AIFCmp1.asxPanel asxRecord 
         Height          =   195
         Left            =   5400
         Top             =   1200
         Visible         =   0   'False
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   344
         BorderStyle     =   0
         BackColor       =   16711680
         Caption         =   "RECORD"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton commandPlay 
         Height          =   675
         Left            =   4470
         TabIndex        =   44
         TabStop         =   0   'False
         ToolTipText     =   "Play from start  [Ctrl + Space]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9B8A0
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton CommandStop 
         Height          =   675
         Left            =   1005
         TabIndex        =   45
         TabStop         =   0   'False
         ToolTipText     =   "Stop [Space]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9C05E
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton CommandPause 
         Height          =   675
         Left            =   1710
         TabIndex        =   46
         TabStop         =   0   'False
         ToolTipText     =   "Pause [Enter]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9C627
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton commandPlaySelection 
         Height          =   675
         Left            =   315
         TabIndex        =   47
         TabStop         =   0   'False
         ToolTipText     =   "Play from cursor or selection [Space]"
         Top             =   120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9CC64
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton CommandStartRec 
         Height          =   675
         Left            =   2400
         TabIndex        =   48
         TabStop         =   0   'False
         ToolTipText     =   "Record [Ctrl + R]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9D30E
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton commandGotoStart 
         Height          =   675
         Left            =   5160
         TabIndex        =   49
         TabStop         =   0   'False
         ToolTipText     =   "Go to start [Ctrl + Home]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9DBD2
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton commandGoToEnd 
         Height          =   675
         Left            =   5850
         TabIndex        =   50
         TabStop         =   0   'False
         ToolTipText     =   "Go to end [Ctrl + End]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9E30C
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnInsertCuePoint 
         Height          =   675
         Left            =   6540
         TabIndex        =   51
         TabStop         =   0   'False
         ToolTipText     =   "Insert marker [M]"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9EA2E
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnRewind 
         Height          =   675
         Left            =   3090
         TabIndex        =   52
         TabStop         =   0   'False
         ToolTipText     =   "Rewind"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9F103
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnForward 
         Height          =   675
         Left            =   3780
         TabIndex        =   53
         TabStop         =   0   'False
         ToolTipText     =   "Forward"
         Top             =   -120
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   1191
         FocusStyle      =   2
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Picture         =   "frm42RecEditor.frx":9F7EC
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblTeljesHossz 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "teljes hossz:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   15240
         TabIndex        =   132
         Top             =   555
         Width           =   1815
      End
      Begin VB.Label lblKijelolesHossza 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Kijelölés hossza:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   15240
         TabIndex        =   131
         Top             =   180
         Width           =   1815
      End
      Begin VB.Label lblKijelolesVege 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Kijelölés vége:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   11400
         TabIndex        =   130
         Top             =   555
         Width           =   1575
      End
      Begin VB.Label lblKijelolesEleje 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Kijelölés eleje:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   11415
         TabIndex        =   129
         Top             =   180
         Width           =   1575
      End
   End
End
Attribute VB_Name = "frm42RecEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit: DefObj A-Z

Public WithEvents TimerPlaybackPos As ccrpTimer
Attribute TimerPlaybackPos.VB_VarHelpID = -1

Dim result As Integer

' conditions
Dim waveformLoaded As Boolean
Dim editorActionIs As String
Dim AfterEditedAction As String

Dim scrollCanStart As Boolean
Dim isZoomed As Boolean
Dim zoomDirection As String

Dim editedIs As Boolean
Dim creatingPeek As Boolean ' disable some function during creating peak
Dim creatingTeasers As Boolean
Dim creatingUnderlay As Boolean

Dim recordCalledFromFadeEditor As Boolean

Dim updatedVoice As Boolean
Dim temporaryFile As String

' save
Public selVoiceFile As String
Public selVoiceID As Long
Public selVoiceTitle As String
Public selvoiceGroupID As Long

' temporary store title and file dragndropped form soundbrowser
Dim tempOpenAyTitle As String
Dim tempOpenAnyFile As String
Dim tempDragCommand As String

' editor conditions
Dim m_bRecAppendMode As Boolean

' global editor position values
Dim m_nMousePressPos As Long
Dim m_nMousePressDiff As Single

Private startPos As Long
Private endPos As Long

Private displayRangeStart As Long
Private displayRangeEnd As Long
Private displayRangeDuration As Long

Private displayRangeStartPreserve As Long
Private displayRangeToPreserve As Long

Dim Bool_EffectProcessed As Boolean
Private displayEffectRangeStartPreserve As Long
Private displayEffectRangeEndToPreserve As Long

Dim markerInPosition As Long
Dim markerOutPosition As Long

Dim controlPressed As Boolean
Dim shiftAndKeyPressed_I As Boolean

Dim cuePointPositionArray() As Long

Dim cuePointPositionArray_temp() As Long ' on undo

Dim editedRangeStart As Long
Dim editedRangeEnd As Long
Dim editedDuration As Long ' used in paste
Dim editedWas As String ' cut or paste

' teaser
Dim teaserIndex As Integer
Dim teaserMaxIndex As Integer
Dim teaserFileExist As Boolean


Dim volumeIsLocked As Boolean
Dim volumeIs As String

Dim dontExit As Boolean

Dim selectionChangedOnPause As Boolean

Dim disableScrollActions As Boolean






Private Sub Amp3dj1_SoundStopped(ByVal nPlayer As Integer)
On Error GoTo ErrorHandler
    
    LevelMeter3.Level = 10
    LevelMeter4.Level = 10
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3dj1_SoundStopped: " & Err.Description)
End Sub

Private Sub Amp3dj1_VUMeterValueChange(ByVal nPlayer As Integer, ByVal nPeakLeft As Integer, ByVal nPeakRight As Integer)
On Error GoTo ErrorHandler
    
    LevelMeter3.Level = nPeakLeft / 327
    LevelMeter4.Level = nPeakRight / 327
    
    'Debug.Print "" & nPeakLeft & " " & nPeakRight
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3dj1_VUMeterValueChange: " & Err.Description)
End Sub





'************************************************************************************************************
'************************************************************************************************************
'*** TOP BUTTONS
'************************************************************************************************************
'************************************************************************************************************
Private Sub cmdImport_Click()
On Error GoTo ErrorHandler
    
    If checkIsEditorActionOn("Import click") = True Or checkIsTeaserActionOn("Import click") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If editedIs = True Then
        AfterEditedAction = "import"
        lblQuestion.Caption = sysCaptions_receditor_question(0)
        pctQuestion.Visible = True
        txtNewFile.Visible = False
        DoEvents
        pctQuestion.ZOrder 0
        Exit Sub
    End If
    
    Dim sFile As String
    Dim sFileTitle As String
    
    With dlgCommonDialog
        .DialogTitle = "Hanganyag importálása"
        .CancelError = True
        .Filter = "Hanganyagok (*.mp3;*.mp2;*.wav;)|*.mp3;*.mp2;*.wav;|mp3 hanganyagok (*.mp3)|*.mp3;|mp2 hanganyagok (*.mp2)|*.mp2;|Windows PCM (*.wav)|*.wav;|"
        .ShowOpen
        If Len(.FileName) = 0 Then
            Exit Sub
        End If
        sFile = .FileName
        sFileTitle = .FileTitle
        sFileTitle = Replace$(sFileTitle, ".mp3", "")
        sFileTitle = Replace$(sFileTitle, ".mp2", "")
        sFileTitle = Replace$(sFileTitle, ".wav", "")
        sFileTitle = Replace$(sFileTitle, ".MP3", "")
        sFileTitle = Replace$(sFileTitle, ".MP2", "")
        sFileTitle = Replace$(sFileTitle, ".WAV", "")
        txtVoiceTitle.text = sFileTitle
        updatedVoice = False
    End With
    
    If sFileExist(sFile) = True Then
        editedIs = True
        Call EditorLoadFile(sFile)
        'Call LogWrite("Import file", sFile, "")
    End If
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Select Case Err
        Case 32755 '  Dialog Cancelled
            'MsgBox "You cancelled the dialog box" & " " & updatedVoice
        Case Else
            Call ErrorLogWrite("ERR", "cmdImport_Click: " & Err.Number)
    End Select
End Sub

Public Sub openAnyFile(ByVal title As String, ByVal sFileName As String)
On Error GoTo ErrorHandler
    
    If sFileExist(sFileName) = True Then
        editedIs = True
        
        If (m_booKeyCtrl_Common = False And controlPressed = False) Or ActiveSoundEditor1.GetSoundDuration = 0 Then
            txtVoiceTitle.text = title
            updatedVoice = False
            
            Call EditorLoadFile(sFileName)
        Else
            Call EditorAppendFile(sFileName)
        End If
        'Call LogWrite("Import file", sFile, "")
    End If
    
    m_booKeyCtrl_Common = False
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openAnyFile: " & Err.Number)
End Sub

Public Sub openThisVoiceFromSoundBrowser(selFlag As String, selID As Long, selTitle As String)
On Error GoTo ErrorHandler
    
    updatedVoice = True
    recordCalledFromFadeEditor = False
    
    If (m_booKeyCtrl_Common = False And controlPressed = False) Or ActiveSoundEditor1.GetSoundDuration = 0 Then
        selVoiceID = selID
        selVoiceFile = GetTotalPath(selFlag, selID)
        selVoiceTitle = selTitle
        txtVoiceTitle.text = selTitle
    
        Call EditorLoadFile(selVoiceFile)
    Else
        Call EditorAppendFile(selVoiceFile)
    End If
    
    m_booKeyCtrl_Common = False
    
    'Call LogWrite("load voice from browser", selTitle & " ID: " & selVoiceID, "")
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openThisVoiceFromSoundBrowser" & Err.Number)
End Sub

Private Sub EditorAppendFile(ByVal FileName As String)
On Error GoTo ErrorHandler
    
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    'btnInsertCuePoint_Click
    
    'Debug.Print "append file"
    
  
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    ' predispose the insert position
    If bSelectionAvailable = BOOL_TRUE Then
        ActiveSoundEditor1.SetInsertPos nBeginSelectionInMs
    Else
        If nBeginSelectionInMs = 0 Then
            ActiveSoundEditor1.SetInsertPos 0
        Else
            ActiveSoundEditor1.SetInsertPos -1
        End If
    End If
    
    ' set insert mode and get sound data from the chosen file
    ActiveSoundEditor1.SetLoadingMode LOAD_MODE_INSERT
    If ActiveSoundEditor1.LoadSound(FileName) <> ERR_NOERROR Then
        MsgBox "Cannot load file " & FileName & " due to error " & ActiveSoundEditor1.LastError
        Exit Sub
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "EditorAppendFile" & Err.Number)
End Sub

Private Sub EditorLoadFile(ByVal FileName As String)
On Error GoTo ErrorHandler
    
    Dim markersFile As String
    
    'Debug.Print "load file"
    
    ' free the actual editing session
    ActiveSoundEditor1.closeSound
    
    ' reset formatted strings
    setSelectionPosition 0, 0, 0
    
    clearCuePoints
    
    setMainCursorPosition 0
    
    If Len(FileName) = 0 Then
        Exit Sub
    End If
    
    pctEditorActivity.Visible = True
    DoEvents
    
    ' load the new song
    ActiveSoundEditor1.SetLoadingMode LOAD_MODE_NEW
    
    ' reset display range
    displayRangeStartPreserve = 0
    
    If ActiveSoundEditor1.LoadSound(FileName) <> ERR_NOERROR Then
        Call ErrorLogWrite("ERR", "EditorLoadFile: Cannot load file" & FileName & " " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError))
        'addLogEvent "Cannot load file " & FileName & " due to error " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
        Exit Sub
    End If
    
    markersFile = Left$(FileName, Len(FileName) - 4) & ".mrk"
    If sFileExist(markersFile) = True Then
        ActiveSoundEditor1.WaveformAnalyzer.VerticalLinesLoad markersFile
        addStoredCuePointsToArray markersFile
    End If
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "EditorLoadFile: " & Err.Number)
End Sub



Private Sub cmdEditCut_Click()
On Error GoTo ErrorHandler

    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    If checkIsEditorActionOn("cut") = True Or checkIsTeaserActionOn("cut") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    If bSelectionAvailable = BOOL_FALSE Then
        'addLogEvent "No selection(1): " & GetShortTime(nBeginSelectionInMs / 1000) & " " & GetShortTime(nEndSelectionInMs / 1000)
        ' no selection
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ' check if we have simply selected a position (vertical dotted line)
    If nBeginSelectionInMs = nEndSelectionInMs Then
        'addLogEvent "No selection(2): " & GetShortTime(nBeginSelectionInMs / 1000) & " " & GetShortTime(nEndSelectionInMs / 1000)
        ' no selection
        pctLeft.SetFocus
        Exit Sub
    End If
    
    'Call LogWrite("Cut (cp/del)", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    
    ' copy the selected range into the clipboard
    cmdEditCopy_Click
    'Debug.Print "EditCopy " & Now
    DoEvents
    
    ' delete selected range
    deleteSelection
    'Debug.Print "EditDeleteSel " & Now
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditCut_Click: " & Err.Number)
End Sub

Private Sub cmdEditCopy_Click()
On Error GoTo ErrorHandler

    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim toExitSub As Boolean
    
    If checkIsEditorActionOn("copy") = True Or checkIsTeaserActionOn("copy") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    If bSelectionAvailable = BOOL_FALSE Then
        ' no selection
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ' check if we have simply selected a position (vertical dotted line)
    If nBeginSelectionInMs = nEndSelectionInMs Then
        ' no selection
        pctLeft.SetFocus
        toExitSub = True
    End If
    
    If toExitSub = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    'nBeginSelectionInMs

    ' copy the selected range into the clipboard
    ActiveSoundEditor1.CopyRangeToClipboard nBeginSelectionInMs, nEndSelectionInMs
    editedDuration = nEndSelectionInMs - nBeginSelectionInMs
    
    'Call LogWrite("Copy", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditCopy_Click: " & Err.Number)
End Sub

Private Sub cmdEditPasteInsert_Click()
On Error GoTo ErrorHandler

    ' get the position selected on the waveform analyzer, if any
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
     
    If checkIsEditorActionOn("paste") = True Or checkIsTeaserActionOn("paste") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If ActiveSoundEditor1.IsSoundAvailableInClipboard = False Then
        ErrorLogWrite "", "Paste: no sound in clipboard"
        Exit Sub
    End If
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    If bSelectionAvailable = BOOL_TRUE Then
        ' paste at the given position
        ActiveSoundEditor1.SetInsertPos nBeginSelectionInMs
    Else
        ' paste at position 0
        nBeginSelectionInMs = 0
        ActiveSoundEditor1.SetInsertPos 0
    End If
    
    ' set insert mode
    ActiveSoundEditor1.SetLoadingMode LOAD_MODE_INSERT
    
    ' paste clipboard contents
    If ActiveSoundEditor1.LoadSoundFromClipboard() <> ERR_NOERROR Then
        ErrorLogWrite "", "Cannot paste from system clipboard"
        pctLeft.SetFocus
    Else
        editedRangeStart = nBeginSelectionInMs
        editedRangeEnd = nBeginSelectionInMs + editedDuration
        editedWas = "paste"
        actualizeCuePoints
'        If editedRangeStart > 0 Or editedRangeEnd > 0 Then
'
'        End If
    End If
    
    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, nBeginSelectionInMs, nBeginSelectionInMs
    
    'Call LogWrite("Paste", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    
    editedIs = True
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditPasteInsert_Click: " & Err.Number)
End Sub

Private Sub cmdEditUndo_Click()
On Error GoTo ErrorHandler
    
    If checkIsEditorActionOn("undo") = True Or checkIsTeaserActionOn("undo") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ' perform undo operation
    ActiveSoundEditor1.UndoApply
    
    'Call LogWrite("Undo", txtVoiceTitle.text, "")
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditUndo_Click: " & Err.Number)
End Sub

Private Sub deleteSelection()
On Error GoTo ErrorHandler

    ' get selection limits
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    If bSelectionAvailable = BOOL_FALSE Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ' delete the selected range
    If ActiveSoundEditor1.DeleteRange(nBeginSelectionInMs, nEndSelectionInMs) <> ERR_NOERROR Then
        ErrorLogWrite "", "Cannot delete range: " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
    Else
        editedRangeStart = nBeginSelectionInMs
        editedRangeEnd = nEndSelectionInMs
        editedDuration = nEndSelectionInMs - nBeginSelectionInMs
        editedWas = "cut"
    End If
    
    'addLogEvent m_nMousePressPos & " " & nBeginSelectionInMs
    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, m_nMousePressPos, m_nMousePressPos
    
    'Call LogWrite("Delete", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteSelection: " & Err.Number)
End Sub


Private Sub cmdNew_Click()
On Error GoTo ErrorHandler
    
    If editedIs = True Then
        AfterEditedAction = "new"
        pctQuestion.Visible = True
        txtNewFile.Visible = False
        DoEvents
        pctQuestion.ZOrder 0
        lblQuestion.Caption = sysCaptions_receditor_question(0)
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ActiveSoundRecorder1.RecordedSound.FreeMemory
    ActiveSoundEditor1.closeSound
    Me.Amp3dj1.closeSound 0
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdNew_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrorHandler

    If checkIsEditorActionOn("OK") = True Or checkIsTeaserActionOn("OK") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If editedIs = True Then
        AfterEditedAction = "close"
        pctQuestion.Visible = True
        txtNewFile.Visible = False
        DoEvents
        pctQuestion.ZOrder 0
        lblQuestion.Caption = sysCaptions_receditor_question(0)
        pctLeft.SetFocus
        Exit Sub
    End If
    
'    If loadedFromPlayer = True Then ' And receditorLeft = 0   receditorLeft=0 means, that monitor is not in dual monitor mode
'        remoteCommandIS = "|WSKPL|vohi|"
'        sendCommandToPlayer
'        setPosition (1)
'    End If
    
    ' free the actual editing session
    clearCuePoints
    
    ActiveSoundEditor1.closeSound
    txtVoiceTitle.text = ""
    setSelectionPosition 0, 0, 0
    
    editorActionIs = ""
    editedIs = False
    
    setMainCursorPosition 0
    
    ' reset display range
    displayRangeStartPreserve = 0
    
    ' set updatedvoice to false, preserve updating same voice after Player activities
    updatedVoice = False
    'optRecMode(0).value = True
    
    'reset teaser
    pgbTeasers.Visible = False
    creatingTeasers = False
    ' reset teasermode
    Call ActiveSoundEditor1.SetLoadingRange(0, -1)
    ActiveSoundEditor1.WaveformAnalyzer.FreeMemory   'added 20110128
    
    activateTopButton "voicerecorder", 0
    
    
    showOrHideRecEditor False
    showSoundBrowser True
    
    'Call LogWrite("OK", "", "")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdOK_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub cmdCloseOK_Click()
On Error GoTo ErrorHandler

    Dim soundPath As String
    
    pctQuestion.Visible = False
    editedIs = False
    
    'Debug.Print AfterEditedAction
    
    Select Case AfterEditedAction
        Case "close"
            Call cmdOK_Click
        Case "new"
            cmdNew_Click
        Case "record"
            Call CommandStartRec_Click
        Case "import"
            Call cmdImport_Click
        Case "tonew"
            performSaveSelectionToNew
        Case "dragndrop"
            Call frm42SoundBrowser.extractDragCommand("receditor", -1, "", -1, -1, tempDragCommand)
        Case "updateexistingvoice"
            Call voiceUpdateVoiceDatabase(selVoiceID, txtVoiceTitle.text, ActiveSoundEditor1.GetSoundDuration(), "RecEditor felvétel módosítása")
            Call saveVoiceFile(selVoiceFile, 0, -1)

            btnSaveThisName.Enabled = True
            
            If sSourceSelectedIndex = 4 Then
                defSortField_Voice = "modified"
                defSortMode_Voice = "desc"
                
                Call WriteDatabaseUpdated("voices")
                Refresh_Database 4, True
            End If
           
            ' set this, to
            updatedVoice = True
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdCloseOK_Click: " & Err.Number)
End Sub

Private Sub cmdCloseCancel_Click()
On Error GoTo ErrorHandler

    pctQuestion.Visible = False
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdCloseCancel_Click: " & Err.Number)
End Sub






Private Sub Form_Activate()
On Error GoTo ErrorHandler
    
    'If App.LogMode = 0 Then Exit Sub
    
    Call checkAndHookForm("receditor", "receditor")
    
    Call WheelUnHook
    If defScrollable = 1 Then
        Call WheelHook(Me)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Voice recorder Form_Activate: " & Err.Number)
End Sub

Private Sub btnEffect_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    
    cntEffContainer(0).Visible = False
    cntEffContainer(1).Visible = False
    cntEffContainer(2).Visible = False
    cntEffContainer(3).Visible = False
    
    cntEffContainer(Index).Visible = True
    
    Select Case Index
        Case 0
            activateEffectButton 0, 1
            activateEffectButton 1, 0
            activateEffectButton 2, 0
            activateEffectButton 3, 0
        Case 1
            activateEffectButton 0, 0
            activateEffectButton 1, 1
            activateEffectButton 2, 0
            activateEffectButton 3, 0
        Case 2
            activateEffectButton 0, 0
            activateEffectButton 1, 0
            activateEffectButton 2, 1
            activateEffectButton 3, 0
        Case 3
            activateEffectButton 0, 0
            activateEffectButton 1, 0
            activateEffectButton 2, 0
            activateEffectButton 3, 1
    End Select
    
    initEqualizer
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnEffect_Click" & Err.Number)
End Sub

Private Sub btnRecordMode_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If Index = 0 Then
        activateRecordModeButton 0, 1
        activateRecordModeButton 1, 0
        optRecMode(1).value = True
        
        defRecordAppendMode = 1
        Call sWriteINI2("Record", "AppendMode", str(1), INIFileRecEditor)
    Else
        activateRecordModeButton 0, 0
        activateRecordModeButton 1, 1
        optRecMode(0).value = True
        
        defRecordAppendMode = 0
        Call sWriteINI2("Record", "AppendMode", str(0), INIFileRecEditor)
    End If
    
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnRecordMode_Click" & Err.Number)
End Sub

Private Sub btnEffectMode_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If Index = 0 Then
        activateEffectModeButton 0, 1
        activateEffectModeButton 1, 0
    Else
        activateEffectModeButton 0, 0
        activateEffectModeButton 1, 1
    End If
    
    cntRightHolder(0).Visible = False
    cntRightHolder(1).Visible = False
    cntRightHolder(2).Visible = False
    
    cntRightHolder(Index).Visible = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnEffectMode_Click" & Err.Number)
End Sub

Private Sub btnEff_yes_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    btnEffect_Click (Index)
    initEqualizer
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnEff_yes_Click: " & Err.Number)
End Sub






















Private Sub Command1_Click()
    Call startRecording(False, 1, defCreateTemporaryFile)
End Sub

Private Sub Command2_Click()
    Call stopRecording(False, defCreateTemporaryFile)
End Sub









Private Sub imgToLock_Click()
On Error GoTo ErrorHandler

    volumeIsLocked = Not volumeIsLocked
    
    If volumeIsLocked = True Then
        Set imgToLock.Picture = Me.imlToLock.ListImages(2).Picture
    Else
        Set imgToLock.Picture = Me.imlToLock.ListImages(1).Picture
    End If
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "imgToLock_Click" & Err.Number)
End Sub





Private Sub sldInputLevel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldInputLevel
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldInputLevel_MouseMove: " & Err.Description & " " & Erl)
End Sub

Private Sub selectAllIfEffectWanted()
10    On Error GoTo ErrorHandler
          
          Dim bSelectionAvailable As Boolean
          Dim nBeginSelectionInMs As Long
          Dim nEndSelectionInMs As Long
          
20        ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
30        If bSelectionAvailable = BOOL_FALSE Then
40            ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, 0, -1
50        End If
          
60    Exit Sub
ErrorHandler:
70        Call ErrorLogWrite("ERR", "selectAllIfEffectWanted: " & Err.Description & " " & Erl)
End Sub

Private Sub sldVolume_Left_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    selectAllIfEffectWanted
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Left_MouseDown" & Err.Number)
End Sub

Private Sub sldVolume_Right_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    selectAllIfEffectWanted
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Right_MouseDown" & Err.Number)
End Sub

Private Sub sldVolume_left_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldVolume_Left
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_left_MouseMove" & Err.Number)
End Sub

Private Sub sldVolume_right_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldVolume_Right
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_right_MouseMove" & Err.Number)
End Sub

Private Sub sldNormalize1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldNormalize1
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize1_MouseMove" & Err.Number)
End Sub

Private Sub sldNormalize2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldNormalize2
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize2_MouseMove" & Err.Number)
End Sub

Private Sub sldNormalize3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldNormalize3
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize3_MouseMove" & Err.Number)
End Sub

Private Sub sldTempo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    With sldTempo
        If X < 0 Or Y < 0 Or X > .Width Or Y > .Height Then
            SetMouseCursor IDC_ARROW
        Else
            SetMouseCursor IDC_HAND
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldTempo_MouseMove" & Err.Number)
End Sub


















'******************************************************************************************************
'******************************************************************************************************
'*** BUTTONS SAVE
'******************************************************************************************************
'******************************************************************************************************
Private Sub txtVoiceTitle_GotFocus()
On Error GoTo ErrorHandler
    
    disableScrollActions = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_GotFocus" & Err.Number)
End Sub

Private Sub txtVoiceTitle_LostFocus()
On Error GoTo ErrorHandler
    
    disableScrollActions = False
    
    With txtVoiceTitle
        .Locked = True
        .backColor = &H8000000F
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_LostFocus" & Err.Number)
End Sub

Private Sub txtVoiceTitle_Click()
On Error GoTo ErrorHandler
    
    With txtVoiceTitle
        .Locked = False
        .backColor = vbWhite
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_Click" & Err.Number)
End Sub

Private Sub txtVoiceTitle_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler
    
    With txtVoiceTitle
        If KeyAscii = 27 Then
            .Locked = True
            .backColor = &H8000000F
        ElseIf KeyAscii = 13 Then
            .Locked = True
            .backColor = &H8000000F
        
            Call btnSaveThisName_Click
        End If
    End With
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_KeyPress" & Err.Number)
End Sub

Public Sub dragnDropVoice(data As DataObject)
On Error GoTo ErrorHandler
    
    
    
    If checkIsEditorActionOn("OK") = True Or checkIsTeaserActionOn("OK") = True Then
        'Debug.Print "EditorActionOn: " & checkIsEditorActionOn("OK") & " TeaserActionOn: " & checkIsTeaserActionOn("OK")
        clearSelectionFromBrowserItems
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
    Dim thisDestRow As Integer
    Dim commandText As String
    
    If data.GetFormat(vbCFText) Then
        commandText = data.GetData(vbCFText)
        
        'MsgBox commandText
        If Left$(commandText, 16) <> "TRANSFER_browser" Then
            clearSelectionFromBrowserItems
            Exit Sub
        End If
        
        If editedIs = True And m_booKeyCtrl_Common = False And controlPressed = False Then
            AfterEditedAction = "dragndrop"
            tempDragCommand = commandText
            
            pctQuestion.Visible = True
            txtNewFile.Visible = False
            DoEvents
            pctQuestion.ZOrder 0
            lblQuestion.Caption = sysCaptions_receditor_question(0)
            clearSelectionFromBrowserItems
            pctLeft.SetFocus
            Exit Sub
        End If
         
        Call frm42SoundBrowser.extractDragCommand("receditor", -1, "", -1, -1, commandText)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dragnDropVoice" & Err.Number)
End Sub

Private Sub txtVoiceTitle_OLEDragDrop(data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    oleMovedToRecorderArea = False
    dragnDropVoice data
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_OLEDragDrop" & Err.Number)
End Sub

Private Sub txtVoiceTitle_OLEDragOver(data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, state As Integer)
On Error GoTo ErrorHandler
    
    checkOleSource
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_OLEDragOver" & Err.Number)
End Sub

Private Sub cntTopControls_OLEDragDrop(data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    oleMovedToRecorderArea = False
    dragnDropVoice data
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cntTopControls_OLEDragDrop" & Err.Number)
End Sub

Private Sub cntTopControls_OLEDragOver(data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, state As Integer)
On Error GoTo ErrorHandler
    
    checkOleSource
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cntTopControls_OLEDragOver" & Err.Number)
End Sub

Private Sub cntTopButtons_OLEDragDrop(data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    oleMovedToRecorderArea = False
    dragnDropVoice data
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cntTopButtons_OLEDragDrop" & Err.Number)
End Sub

Private Sub cntTopButtons_OLEDragOver(data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, state As Integer)
On Error GoTo ErrorHandler
    
    checkOleSource
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cntTopButtons_OLEDragOver" & Err.Number)
End Sub

Private Sub checkOleSource()
On Error GoTo ErrorHandler
    
    If oleMovedToRecorderArea = False Then
        Select Case oleSource
            Case "song", "mp3", "jingle", "voice"
                oleMovedToRecorderArea = True
        End Select
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkOleSource" & Err.Number)
End Sub

Private Sub btnSaveThisName_Click()
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim soundFile As String
    
    Dim nowTime As Long
    Dim msLength As Long
    Dim checkOlderFile As String
    
    Dim selSoundInfo As String
   
    If checkIsEditorActionOn("Save this name") = True Or checkIsTeaserActionOn("Save this name") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If ActiveSoundEditor1.GetSoundDuration = 0 Then
        ErrorLogWrite "", "Nincs mit elmenteni!"
        pctLeft.SetFocus
        Exit Sub
    End If
    
    btnSaveThisName.Enabled = False
    'asxEditCondition.Caption = "saving: " & txtVoiceTitle.text
    DoEvents

    nowTime = NormalToUnix(Now, "btnSaveThisName_Click")
    msLength = ActiveSoundEditor1.GetSoundDuration()
    'soundInfo = ActiveSoundEditor1.GetFileInfo
    
    If updatedVoice = True Then
        checkOlderFile = checkThisID(selVoiceID, nowTime)
        If Len(checkOlderFile) > 0 Then
            AfterEditedAction = "updateexistingvoice"
            lblQuestion.Caption = sysCaptions_receditor_question(1) & checkOlderFile & "?"
            pctQuestion.Visible = True
            txtNewFile.Visible = False
            DoEvents
            pctQuestion.ZOrder 0
            btnSaveThisName.Enabled = True
            pgbVoiceEditor.Visible = False
            pctEditorActivity.Visible = False
            cmdCloseOK.SetFocus
            Exit Sub
        End If
        
        pgbVoiceEditor.Visible = True
        pctEditorActivity.Visible = True
        btnSaveThisName.Enabled = False
        DoEvents
        
        Call voiceUpdateVoiceDatabase(selVoiceID, txtVoiceTitle.text, msLength, "RecEditor felvétel módosítása")
        Call saveVoiceFile(selVoiceFile, 0, -1)
        'Call LogWrite("SaveThisName", "ID: " & selVoiceID & " updated: yes " & txtVoiceTitle.text, "")
    Else
        selSoundInfo = GetInfos_Short_MMS
        soundID = AddNewSound_OtherSound(selSoundInfo, "V", "", txtVoiceTitle.text, "", msLength, 0, _
                                        0, 0, 0, 0, 0, 0, "", selvoiceGroupID, "", CLng(metaDataRadioOwnerIs(4)), "Surfer: Recorder felvétel")
            
        If soundID > 0 Then
            soundFile = GetTotalPath("V", soundID)
            Call saveVoiceFile(soundFile, 0, -1)
            'Call LogWrite("SaveThisName", "ID: " & soundID & " new: yes " & txtVoiceTitle.text, "")
            
            selVoiceID = soundID
            selVoiceFile = soundFile
        End If
    End If
    
    btnSaveThisName.Enabled = True
    
    If sSourceSelectedIndex = 4 Then
        defSortField_Voice = "modified"
        defSortMode_Voice = "desc"
        
        Call WriteDatabaseUpdated("voices")
        Refresh_Database 4, True
    End If
    
    pctLeft.SetFocus
    
    ' set this, to
    updatedVoice = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("Receditor", "btnSaveThisName_Click: " & Err.Number & Erl)
    btnSaveThisName.Enabled = True
End Sub

Private Function checkThisID(ID As Long, nowTime As Long) As String
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim strCheck As String

    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT " & def_00_Title & " FROM " & defTblVoice & " WHERE " & def_00_ID & " = " & ID & " AND " & def_03_RecordModifyDate & " < " & nowTime - 1, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly

    If rs.RecordCount > 0 Then strCheck = Format(rs(0))

    rs.close
    Set rs = Nothing
    checkThisID = strCheck

Exit Function
ErrorHandler:
    Call ErrorLogWrite("Receditor", "checkThisID: " & Err.Number & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
End Function

Private Sub btnSaveSelectionToNew_Click()
On Error GoTo ErrorHandler
    
    AfterEditedAction = "tonew"
    lblQuestion.Caption = sysCaptions_receditor_question(2) & vbNewLine & sysCaptions_receditor_expression(14)
    
    txtNewFile.text = sysCaptions_common_expression(167) & ": " & txtVoiceTitle.text    '"másolat: " &
    pctQuestion.Visible = True
    txtNewFile.Visible = True
    txtNewFile.SetFocus
    txtNewFile.selStart = 0
    txtNewFile.selLength = Len(txtNewFile.text)
    
    DoEvents
    pctQuestion.ZOrder 0
    'Exit Sub
            
    
    'performSaveSelectionToNew
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("Receditor", "btnSaveSelectionToNew_Click: " & Err.Number & Erl)
    btnSaveSelectionToNew.Enabled = True
End Sub

Private Sub performSaveSelectionToNew()
On Error GoTo ErrorHandler
    
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim soundID As Long
    Dim soundFile As String
    
    Dim nowTime As Long
    Dim msLength As Long
    Dim checkOlderFile As String
    
    Dim selSoundInfo As String
   
    If checkIsEditorActionOn("Save this name") = True Or checkIsTeaserActionOn("Save this name") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
   
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    If bSelectionAvailable = BOOL_FALSE Or nBeginSelectionInMs = nEndSelectionInMs Then
        nBeginSelectionInMs = 0
        nEndSelectionInMs = -1
        
        msLength = ActiveSoundEditor1.GetSoundDuration
    Else
        msLength = nEndSelectionInMs - nBeginSelectionInMs
    End If
    
    If ActiveSoundEditor1.GetSoundDuration = 0 Then
        ErrorLogWrite "", "Nincs mit elmenteni!"
        pctLeft.SetFocus
        Exit Sub
    End If
    
    btnSaveSelectionToNew.Enabled = False
    'asxEditCondition.Caption = "saving: " & txtVoiceTitle.text
    DoEvents

    nowTime = NormalToUnix(Now, "btnSaveSelectionToNew_Click")
    
    selSoundInfo = GetInfos_Short_MMS
    soundID = AddNewSound_OtherSound(selSoundInfo, "V", "", Trim$(txtNewFile.text), "", msLength, 0, _
                                        0, 0, 0, 0, 0, 0, "", selvoiceGroupID, "", CLng(metaDataRadioOwnerIs(4)), "Surfer: Recorder hanganyag másolata")
            
    If soundID > 0 Then
        soundFile = GetTotalPath("V", soundID)
        Call saveVoiceFile(soundFile, nBeginSelectionInMs, nEndSelectionInMs)
        'Call LogWrite("SaveThisName", "ID: " & soundID & " new: yes " & txtVoiceTitle.text, "")
        
        selVoiceID = soundID
        selVoiceFile = soundFile
    End If
    
    btnSaveSelectionToNew.Enabled = True
    
    If sSourceSelectedIndex = 4 Then
        defSortField_Voice = "modified"
        defSortMode_Voice = "desc"
        
        Call WriteDatabaseUpdated("voices")
        Refresh_Database 4, True
    End If
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("Receditor", "performSaveSelectionToNew: " & Err.Number & Erl)
    btnSaveSelectionToNew.Enabled = True
End Sub

Private Sub SaveTempFileToDatabase()
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim soundFile As String
    Dim soundPath As String
    Dim destDir As String
    
    Dim nowTime As Long
    Dim msLength As Long
    
    Dim selSoundInfo As String
    
    nowTime = NormalToUnix(Now, "SaveTempFileToDatabase")
    msLength = GetSoundMSLength(temporaryFile)
    
    selSoundInfo = GetInfos_Short_MMS
    
    soundID = AddNewSound_OtherSound(selSoundInfo, "V", "", txtVoiceTitle.text, "", msLength, 0, _
                                        0, 0, 0, 0, 0, 0, "", selvoiceGroupID, "", 0, "Surfer: Recorder biztonsági felvétel")
            
            
    soundFile = GetTotalPath("V", soundID)
    soundPath = get42SoundPath("V", soundID)
    destDir = ExtractPath(soundFile)

    If DirExists(destDir) = False Then
        CreateDir (destDir)
        'addLogEvent destDir & " created"
    End If
    
    Call CopyFast(temporaryFile, soundFile, pgbVoiceEditor)
    'Call LogWrite("SavePlayerVoice", "ID: " & soundID & " new: yes " & txtVoiceTitle.text, "")
    
'    If recordCalledFromFadeEditor = True Then
'        remoteCommandIS = "|WSKPL|voop|V|" & txtVoiceTitle.text & "|" & msLength & "|" & soundID & "|" & soundPath
'        sendCommandToPlayer
'    End If
            
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("Receditor", "SaveTempFileToDatabase: " & Err.Description & Erl)
End Sub

Private Sub btnSaveToRadio_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim soundFile As String
    Dim nowTime As Long
    Dim msLength As Long
    Dim radioOwn As Integer
    
    Dim selSoundInfo As String

    If checkIsEditorActionOn("Save to radio") = True Or checkIsTeaserActionOn("Save to radio") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If ActiveSoundEditor1.GetSoundDuration = 0 Then
        ErrorLogWrite "", "Nincs mit elmenteni!"
        pctLeft.SetFocus
        Exit Sub
    End If

    btnSaveToRadio(Index).Enabled = False
    
    'asxEditCondition.Caption = "saving: " & txtVoiceTitle.text & " (" & btnSaveToRadio(Index).Caption & ")"
    DoEvents

    nowTime = NormalToUnix(Now, "btnSaveToRadio_Click")
    msLength = ActiveSoundEditor1.GetSoundDuration()
    radioOwn = checkNumeric(btnSaveToRadio(Index).Tag)
    
    selSoundInfo = GetInfos_Short_MMS
    
    soundID = AddNewSound_OtherSound(selSoundInfo, "V", "", txtVoiceTitle.text & " (" & btnSaveToRadio(Index).Caption & ")", "", msLength, 0, _
                                        0, 0, 0, 0, 0, 0, "", selvoiceGroupID, "", CLng(radioOwn), "Surfer: Recorder felvétel")
    
    If soundID > 0 Then
        soundFile = GetTotalPath("V", soundID)
        Call saveVoiceFile(soundFile, 0, -1)
        
        'Call LogWrite("Save to radio", "ID: " & soundID & " new: yes " & txtVoiceTitle.text & " (" & btnSaveToRadio(Index).Caption & ")", "")
        
        'Call DataGetVoice(selvoiceGroupID)
        btnSaveToRadio(Index).backColor = &HC0FFC0
    End If
    
    btnSaveToRadio(Index).Enabled = True
    pctLeft.SetFocus
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnSaveToRadio_Click: " & Err.Number & Erl)
    btnSaveToRadio(Index).Enabled = True
End Sub

Private Sub saveVoiceFile(ByVal FileName As String, ByVal posFrom As Long, posTo As Long)
10    On Error GoTo ErrorHandler

          Dim nResampleFrequency As Long
          Dim nResampleChannels As Long
          
          Dim destDir As String
          
          Dim markersFile As String
           

          
20        destDir = ExtractPath(FileName)

30        If DirExists(destDir) = False Then
40            CreateDir (destDir)
              'addLogEvent destDir & " created"
50        End If
          
60        nResampleFrequency = defEncoderSampleRate
          
70        If defEncoderMode = 0 Then
80            nResampleChannels = 2
90        Else
100           nResampleChannels = 1
110       End If
          
          
120       If defRecordEncodeMode = 1 Then
130           ActiveSoundEditor1.EncodeFormats.FormatToUse = ENCODING_FORMAT_WAV
140           ActiveSoundEditor1.EncodeFormats.WAV.EncodeMode = WAV_ENCODE_PCM_S16
150       Else
160           ActiveSoundEditor1.EncodeFormats.FormatToUse = ENCODING_FORMAT_MP3
170           ActiveSoundEditor1.EncodeFormats.MP3.EncodeMode = MP3_ENCODE_PRESETS
180           ActiveSoundEditor1.EncodeFormats.MP3.preset = MP3_PRESET_INSANE  'MP3_PRESET_STANDARD
190       End If
          
          
200       markersFile = Left$(FileName, Len(FileName) - 4) & ".mrk"
210       ActiveSoundEditor1.WaveformAnalyzer.VerticalLinesSave markersFile ' markersFile
          
          
          ' resample and export sound to the given file
220       ActiveSoundEditor1.ExportToFile nResampleFrequency, nResampleChannels, 0, posFrom, posTo, FileName
          
230   Exit Sub
ErrorHandler:
          'flxVoice.Enabled = True
240       Call ErrorLogWrite("ERR", "saveVoiceFile: " & Err.Description & " " & Erl)
End Sub

Private Sub btnExportSound_Click()
On Error GoTo ErrorHandler
    
    Dim selTitle As String
    Dim exportPath As String
    Dim thisExtension As String
    
    'Debug.Print selVoiceFile
    If Len(selVoiceFile) = 0 Then Exit Sub
    'If sFileExist2(selVoiceFile) = False Then Exit Sub
    
    btnExportSound.Enabled = False
    DoEvents
    
    If DirExists(defSoundExportPath) = False Then
        exportPath = defLocalDocumentsPath
    Else
        exportPath = defSoundExportPath
    End If
    Call MakeSureDirectoryPathExists(exportPath)
     
    selTitle = "voiceeditor_export_" & convertData(txtVoiceTitle.text)
    If Len(txtVoiceTitle.text) = 0 Then selTitle = "export_" & Format(Now, "yyyyMMdd_HHmmss")
    thisExtension = GetSoundExtension(selVoiceFile)
    
    Call CopyFast(selVoiceFile, exportPath & selTitle & "." & thisExtension, pgbVoiceEditor)
     
    btnExportSound.Enabled = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnExportSound_Click: " & Err.Number & Erl)
End Sub

Private Function convertData(inputString As String) As String
On Error GoTo ErrorHandler
    
    Dim strtoclean As String
    
    strtoclean = LCase(inputString)
    strtoclean = Replace$(strtoclean, "á", "a")
    strtoclean = Replace$(strtoclean, "é", "e")
    strtoclean = Replace$(strtoclean, "í", "i")
    strtoclean = Replace$(strtoclean, "ó", "o")
    strtoclean = Replace$(strtoclean, "ö", "o")
    strtoclean = Replace$(strtoclean, "õ", "o")
    strtoclean = Replace$(strtoclean, "ú", "u")
    strtoclean = Replace$(strtoclean, "ü", "u")
    strtoclean = Replace$(strtoclean, "û", "u")
    strtoclean = Replace$(strtoclean, "&&", "and")
    strtoclean = Replace$(strtoclean, "&", "and")
    strtoclean = Replace$(strtoclean, ".", "-")
    strtoclean = Replace$(strtoclean, ":", "-")

    convertData = Trim(strtoclean)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "convertData: " & Err.Number & " " & Err.Description & " " & Erl)
End Function




'
'Private Sub cmdEffectsUndo_Click()
'On Error GoTo ErrorHandler
'
'    If checkIsEditorActionOn("EffectsUndo") = True Or checkIsTeaserActionOn("EffectsUndo") = True Then
'        pctLeft.SetFocus
'        Exit Sub
'    End If
'
'
'    'Call LogWrite("Undo Effect (und)", "big button", "")
'    ActiveSoundEditor1.UndoApply
'
'    pctLeft.SetFocus
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "cmdEffectsUndo_Click: " & Err.Number)
'End Sub

'******************************************************************************************************
'******************************************************************************************************
'***
'******************************************************************************************************
'******************************************************************************************************


Private Sub selectFromCursorToBeginning()
On Error GoTo ErrorHandler
    
    Debug.Print "selectFromCursorToBeginning"
    
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, 0, m_nMousePressPos
    
    ' probably will delete selection set sursor to 0 after waveform analisys
    m_nMousePressPos = 0
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "selectFromCursorToBeginning: " & Err.Number)
End Sub

Private Sub selectFromCursorToEnd()
On Error GoTo ErrorHandler

    Debug.Print "selectFromCursorToEnd"
    
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, m_nMousePressPos, -1
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "selectFromCursorToEnd: " & Err.Number)
End Sub

Private Sub cmdDeselect_Click()
On Error GoTo ErrorHandler
    
    
    ' this opction is better, cursor will be in previous place
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, m_nMousePressPos, m_nMousePressPos
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdDeselect_Click: " & Err.Number)
End Sub

Private Sub moveSelectionLeft()
On Error GoTo ErrorHandler

    'Private displayRangeStart As Long
'Private displayRangeEnd As Long
'Private displayRangeDuration As Long
    
    
    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, startPos - 100, endPos - 100
    'ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange displayRangeStart, displayRangeStart + displayRangeDuration
    
    
    'addLogEvent "to left: " & startPos & " " & endPos
    
    ActiveSoundEditor1.WaveformAnalyzer.Scroll -500

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "moveSelectionLeft: " & Err.Number)
End Sub

Private Sub GetSelectedRange(ByRef nBeginSelectionInMs As Long, ByRef nEndSelectionInMs As Long)
On Error GoTo ErrorHandler

    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    If bSelectionAvailable = BOOL_FALSE Then
        ' apply the effect on the whole sound
        nBeginSelectionInMs = 0
        nEndSelectionInMs = -1
    End If
    
    ' check if we have simply selected a position (vertical dotted line)
    If nBeginSelectionInMs = nEndSelectionInMs Then
        ' apply the effect till the end of sound
        nBeginSelectionInMs = 0
        nEndSelectionInMs = -1
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetSelectedRange: " & Err.Number)
End Sub

Private Sub moveSelectionRight()
On Error GoTo ErrorHandler

    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, startPos + 100, endPos + 100
    'addLogEvent "to right: " & startPos & " " & endPos
    
    ActiveSoundEditor1.WaveformAnalyzer.Scroll 500
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "moveSelectionRight: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** BUTTONS
'************************************************************************************************************
'************************************************************************************************************
Private Sub cmdEditZoomIn_Click()
On Error GoTo ErrorHandler
    
    isZoomed = True
    zoomDirection = "in"
    ActiveSoundEditor1.WaveformAnalyzer.ZoomIn
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditZoomIn_Click: " & Err.Number)
End Sub

Private Sub cmdEditZoomOut_Click()
On Error GoTo ErrorHandler
    
    If displayRangeDuration = ActiveSoundEditor1.GetSoundDuration Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    isZoomed = True
    zoomDirection = "out"
    ActiveSoundEditor1.WaveformAnalyzer.ZoomOut
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditZoomOut_Click: " & Err.Number)
End Sub

Private Sub btnClear_Click()
On Error GoTo ErrorHandler
    
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, 0, -1
    pctLeft.SetFocus
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnClear_Click: " & Err.Number)
End Sub

Private Sub cmdEditZoomToAll_Click()
On Error GoTo ErrorHandler

    ActiveSoundEditor1.WaveformAnalyzer.ZoomToFullSound
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditZoomToAll_Click: " & Err.Number)
End Sub

Private Sub cmdEditZoomToSelection_Click()
On Error GoTo ErrorHandler
    
    ' get the actual selection
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    If bSelectionAvailable = BOOL_FALSE Or nBeginSelectionInMs = nEndSelectionInMs Then Exit Sub
    
    ActiveSoundEditor1.WaveformAnalyzer.ZoomToSelection BOOL_TRUE
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditZoomToSelection_Click: " & Err.Number)
End Sub

Private Sub btnSelectAll_Click()
On Error GoTo ErrorHandler

    ActiveSoundEditor1.WaveformAnalyzer.ZoomToFullSound
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, 0, -1
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnSelectAll_Click: " & Err.Number)
End Sub

Private Sub commandGotoStart_Click()
On Error GoTo ErrorHandler
    
    If commandGotoStart.Visible = False Then Exit Sub
    
    CommandStop_Click
    
    ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange 0, displayRangeDuration
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, 0, 0
    m_nMousePressPos = 0
    
    If displayRangeDuration > startPos Then
        m_nMousePressDiff = startPos / displayRangeDuration
    End If

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "commandGotoStart_Click: " & Err.Number)
End Sub

Private Sub commandGoToEnd_Click()
On Error GoTo ErrorHandler
    
    Dim soundLength As Long
    
    If commandGoToEnd.Visible = False Then Exit Sub
    
    CommandStop_Click
    
    'addLogEvent "displayRangeDuration: " & displayRangeDuration
    
    soundLength = ActiveSoundEditor1.GetSoundDuration
    ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange soundLength - displayRangeDuration, soundLength
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, soundLength, soundLength
    m_nMousePressPos = soundLength ' - 100
    
    If displayRangeDuration > startPos Then
        m_nMousePressDiff = startPos / displayRangeDuration
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "commandGoToEnd_Click: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** main buttons
'************************************************************************************************************
'************************************************************************************************************

Private Sub CommandPlay_Click()
On Error GoTo ErrorHandler
    
    If CommandPlay.Visible = False Then Exit Sub
    
    If creatingPeek = True Then
        ErrorLogWrite "", "Can't record during peek creation"
        pctLeft.SetFocus
        Exit Sub
    End If
    
     Select Case editorActionIs
        Case "build waveform", "display waveform"
            ErrorLogWrite "", "can't play during waveform build"
            pctLeft.SetFocus
            Exit Sub
        Case "edit"
            ErrorLogWrite "", "can't play during edit"
            pctLeft.SetFocus
            Exit Sub
        Case "isrecording"
            ErrorLogWrite "", "can't play during recording"
            pctLeft.SetFocus
            Exit Sub
        Case "saving"
            ErrorLogWrite "", "can't play during save"
            pctLeft.SetFocus
            Exit Sub
        Case "loading"
            ErrorLogWrite "", "can't play during loading"
            pctLeft.SetFocus
            Exit Sub
    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        ErrorLogWrite "", "can't play during creating Teasers"
        pctLeft.SetFocus
        Exit Sub
    End If
   
    'Call FaderCommandPFL(True)
    
    
    playSoundInRange 0, -1
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandPlay_Click: " & Err.Number)
End Sub

Private Sub CommandPlaySelection_Click()
On Error GoTo ErrorHandler

    ' get the actual selection
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    'Debug.Print "CommandPlaySelection_Click"
    
    If creatingPeek = True Then
        ErrorLogWrite "", "can't play during peek creation"
        pctLeft.SetFocus
        Exit Sub
    End If
    
    Call BASS_SetDevice(defSndCrdPFL)
    
    Select Case editorActionIs
        
        Case "build waveform", "display waveform"
            ErrorLogWrite "", "can't play during waveform build"
            pctLeft.SetFocus
            Exit Sub
        Case "edit"
            ErrorLogWrite "", "can't play during edit"
            pctLeft.SetFocus
            Exit Sub
        Case "isrecording"
            ErrorLogWrite "", "can't play during recording"
            pctLeft.SetFocus
            Exit Sub
        Case "saving"
            ErrorLogWrite "", "can't play during save"
            pctLeft.SetFocus
            Exit Sub
        Case "loading"
            ErrorLogWrite "", "can't play during loading"
            pctLeft.SetFocus
            Exit Sub
    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        ErrorLogWrite "", "can't play during creating Teasers"
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
    If editorActionIs <> "playback paused" Or selectionChangedOnPause = True Then
        ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
        
        Amp3dj1.LoadSoundFromEditingSession 0, Me.ActiveSoundEditor1.hWnd
        Call Amp3dj1.SetPlayerVolume(0, 100)
        
        ActiveSoundEditor1.OutputVolumeSet 0, SCALE_LINEAR
        
        ' if a selection is available
        'If bSelectionAvailable = BOOL_TRUE Then
        If nBeginSelectionInMs < nEndSelectionInMs Then
            'Debug.Print "case 1"
            ' play selected range only
            Amp3dj1.PlaySoundRange 0, nBeginSelectionInMs, nEndSelectionInMs
            If ActiveSoundEditor1.PlaySoundRange(nBeginSelectionInMs, nEndSelectionInMs) <> ERR_NOERROR Then MsgBox getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
            'Call LogWrite("Play selection", "from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to " & GetShortTime(nEndSelectionInMs / 1000), "")
        Else
            'Debug.Print "case 2"
            Amp3dj1.PlaySoundRange 0, nBeginSelectionInMs, -1
            If ActiveSoundEditor1.PlaySoundRange(nBeginSelectionInMs, -1) <> ERR_NOERROR Then MsgBox getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
            'Call LogWrite("Play selection", "from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to the end", "")
        End If
    Else
        ActiveSoundEditor1.ResumeSound
        Amp3dj1.ResumeSound 0
    End If
    
    selectionChangedOnPause = False
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandPlaySelection_Click: " & Err.Description)
End Sub

'---------------------------------------------------------------------------------------
' Procedure : playSoundInRange
' DateTime  : 2012.02.25. 06:45
' Author    : Rendszergazda
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub playSoundInRange(frmPos As Long, toPos As Long)
On Error GoTo ErrorHandler
    
    If Amp3dj1.GetPlayerStatus(0) = SOUND_PAUSED Or Amp3dj1.GetPlayerStatus(0) = SOUND_PLAYING Then
        Amp3dj1.closeSound 0
    End If
    
    If ActiveSoundEditor1.GetPlaybackStatus = 2 Or ActiveSoundEditor1.GetPlaybackStatus = 1 Then ActiveSoundEditor1.StopSound
    
    If frmPos = 0 Then
        ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange 0, displayRangeDuration
        ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, 0, -1
    End If
    
    Amp3dj1.LoadSoundFromEditingSession 0, Me.ActiveSoundEditor1.hWnd
    Call Amp3dj1.SetPlayerVolume(0, 100)
    Amp3dj1.PlaySoundRange 0, frmPos, toPos
    
    ActiveSoundEditor1.OutputVolumeSet 0, SCALE_LINEAR
    
    ActiveSoundEditor1.PlaySoundRange frmPos, toPos ' <> ERR_NOERROR Then MsgBox getMMS_ErrorDescription(ActiveSoundEditor1.LastError)

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playSoundInRange: " & Err.Description)
End Sub

Private Sub stopPlay()
On Error GoTo ErrorHandler
    
    ActiveSoundEditor1.StopSound
    Amp3dj1.StopSound 0
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "stopPlay: " & Err.Number)
End Sub


'Private Sub sldChangeVolume_Change()
'On Error GoTo ErrorHandler
'
'    'Amp3dj1.MixerGetMasterVolume 0
'
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "sldChangeVolume_Change: " & Err.Description)
'End Sub

Public Sub externalFaderstartCommand_StartRecord()
On Error GoTo ErrorHandler
    
    'CommandStop_Click
    CommandStartRec_Click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "externalFaderstartCommand_startRecord: " & Err.Description)
End Sub

Public Sub externalFaderstartCommand_StopRecord()
On Error GoTo ErrorHandler

    CommandStop_Click

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "externalFaderstartCommand_StopRecord: " & Err.Description)
End Sub

Private Sub CommandStartRec_Click()
On Error GoTo ErrorHandler
    
    Dim cAppendMode As Integer
    
    If CommandStartRec.Visible = False Then Exit Sub
        
    If creatingPeek = True Then
        ErrorLogWrite "", "can't record during peek creation"
        pctLeft.SetFocus
        Exit Sub
    End If
        
    Select Case editorActionIs
         Case "build waveform", "display waveform"
            ErrorLogWrite "", "can't record waveform build"
            pctLeft.SetFocus
            Exit Sub
        Case "edit"
            ErrorLogWrite "", "can't record during edit"
            pctLeft.SetFocus
            Exit Sub
        Case "play"
            ErrorLogWrite "", "can't record during play"
            pctLeft.SetFocus
            Exit Sub
        Case "isrecording"
            ErrorLogWrite "", "can't record during recording"
            pctLeft.SetFocus
            Exit Sub
        Case "saving"
            ErrorLogWrite "", "can't record during save"
            pctLeft.SetFocus
            Exit Sub
        Case "loading"
            ErrorLogWrite "", "can't record during loading"
            pctLeft.SetFocus
            Exit Sub
    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        ErrorLogWrite "", "can't record during creating Teasers"
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ' if not append
    If optRecMode(1).value = False Then
        If defNoticeOnUnsavedRecord = 1 And editedIs = True Then
            AfterEditedAction = "record"
            lblQuestion.Caption = sysCaptions_receditor_question(0)
            pctQuestion.Visible = True
            txtNewFile.Visible = False
            DoEvents
            pctQuestion.ZOrder 0
            pctLeft.SetFocus
            Exit Sub
        End If
    End If
    
    recordCalledFromFadeEditor = False ' obviously not called from FadeEditor
    
    Call showWaveform("recorder")
    
    
    If optRecMode(0).value = True Then
        ' new recording
        m_bRecAppendMode = False
        updatedVoice = False
        cAppendMode = 1
        'addLogEvent "" & currentLogin
        clearCuePoints
        
        txtVoiceTitle.text = currentLogin & " voice " & Format(Now, "yyyy.mm.dd hh:mm:ss")
        
    ElseIf optRecMode(1).value = True Then
        ' set the flag for "append" mode
        m_bRecAppendMode = True
        cAppendMode = 0
        
        If Len(Trim$(txtVoiceTitle.text)) = 0 Then txtVoiceTitle.text = currentLogin & " voice " & Format(Now, "yyyy.mm.dd hh:mm:ss")
                        
        btnInsertCuePoint_Click 'insert cue point if record continued
    End If
    
    Call startRecording(False, cAppendMode, defCreateTemporaryFile)
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandStartRec_Click: " & Err.Description)
End Sub

Private Sub CommandStop_Click()
On Error GoTo ErrorHandler
    
    Dim cTemporaryFile As String
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    Select Case editorActionIs
        Case "play", "playback paused"
        
        stopPlay
        'Call FaderCommandPFL(False)
        
        'Call LogWrite("play stopped", txtVoiceTitle.text & " temp: " & cTemporaryFile, "")
        
    Case "record", "record paused"
        Call showWaveform("editor")
        
        Call stopRecording(False, defCreateTemporaryFile)
    Case Else
        stopPlay
    End Select
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandStop_Click: " & Err.Number)
End Sub


Private Sub CommandPause_Click()
On Error GoTo ErrorHandler
    
    If asxRecord.Visible = False Then Exit Sub
    
    Select Case editorActionIs
        Case "record"
            ActiveSoundRecorder1.Pause
        Case "play"
            ActiveSoundEditor1.PauseSound
            Amp3dj1.PauseSound 0
        Case "record paused"
            btnInsertCuePoint_Click 'insert cue point if record continued
            ActiveSoundRecorder1.Resume
        Case "playback paused"
            
            CommandPlaySelection_Click
            
            'startPos = nBeginPosInMs
            'ActiveSoundEditor1.SeekSound startPos, SCALE_MILLISECONDS
            
            'ActiveSoundEditor1.ResumeSound
            
            'Amp3dj1.SeekSound startPos, SCALE_MILLISECONDS
            'Amp3dj1.ResumeSound 0
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandPause_Click: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** the recording process
'************************************************************************************************************
'************************************************************************************************************
Private Sub startRecording(calledFromFadeEditor As Boolean, appedMode As Integer, createTemporaryFile As Integer)
On Error GoTo ErrorHandler
    
    Dim tempFileExtension As String
    Dim tempFilePath As String
    Dim tempFile As String
    
    If calledFromFadeEditor = False Then
        ' create a fresh new recording session
        ActiveSoundRecorder1.SetRecordingMode REC_MODE_NEW
    End If
     
    'If calledFromFadeEditor = True Or createTemporaryFile = 1 Then ActiveSoundRecorder2.SetRecordingMode REC_MODE_NEW
    
    If defRecordEncodeMode = 1 Then
        tempFileExtension = "wav"
    Else
        tempFileExtension = "mp3"
    End If
    
    ' start recording in file
    tempFilePath = defLocalDocumentsPath & "voicerecorder\" & Year(Now) & "\" & Month(Now) & "\" & Day(Now) & "\"
    If MakeSureDirectoryPathExists(tempFilePath) = 0 Then
        tempFile = ""
    Else
        tempFile = tempFilePath & "record_" & Format(Now, "yyMMdd-HHmmss") & "." & tempFileExtension
    End If
    
    If calledFromFadeEditor = False Then ActiveSoundRecorder1.StartFromInputDevice tempFile
    
'    If calledFromFadeEditor = True Or createTemporaryFile = 1 Then
'        temporaryFile = defLocalTMPPath & "rec" & Format(Now, "yymmdd-hhmmss") & ".mp3"
'        ActiveSoundRecorder2.StartFromInputDevice temporaryFile
'    End If
    
    'Call LogWrite("Recording started", txtVoiceTitle.text & " temp: " & createTemporaryFile & " append: " & appedMode, "")
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "startRecording: " & Err.Number)
End Sub

Private Sub stopRecording(calledFromFadeEditor As Boolean, createTemporaryFile As Integer)
On Error GoTo ErrorHandler
    
    If calledFromFadeEditor = False Then ActiveSoundRecorder1.Stop
        
    If calledFromFadeEditor = True Or createTemporaryFile = 1 Then
        ActiveSoundRecorder2.Stop
    End If
        
    'Call LogWrite("Recording stopped", txtVoiceTitle.text & " temp: " & createTemporaryFile, "")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "stopRecording: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** ActiveSoundRecorder1
'************************************************************************************************************
'************************************************************************************************************

Private Sub ActiveSoundRecorder1_RecordingStarted()
On Error GoTo ErrorHandler

    CommandStartRec.Visible = False
    CommandStop.Visible = True
    
    CommandPlay.Visible = False
    commandPlaySelection.Visible = False
    
    commandGotoStart.Visible = False
    commandGoToEnd.Visible = False
    
    'lblPosition.TextColor = vbRed    'vbWhite
    
    editorActionIs = "record"
    
    showPause False
    
    asxRecord.Caption = "record"
    asxRecord.backColor = vbRed
    asxRecord.Visible = True
    
    trackerAction_CreateCommandAndSendToApplication "TRANSFER_rec_sta"
    
    'flxVoice.height = flxVoice.height - 200
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingDuration(ByVal nDuration As Long)
On Error GoTo ErrorHandler
    
    
    Dim totalDuration As Long

    If m_bRecAppendMode = False Then
        totalDuration = nDuration
    Else
        totalDuration = nDuration + ActiveSoundEditor1.GetSoundDuration
    End If

    setMainCursorPosition totalDuration
    editorActionIs = "record"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingDuration: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingPosition(ByVal nPosition As Long)
On Error GoTo ErrorHandler

'    Dim totalDuration As Long
'
'    If m_bRecAppendMode = False Then
'        totalDuration = nPosition
'    Else
'        totalDuration = nPosition + ActiveSoundEditor1.GetSoundDuration
'    End If
'
'    'frm42SoundBrowser.Caption = totalDuration
'
'    setMainCursorPosition totalDuration
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingPosition: " & Err.Number)
End Sub


Private Sub ActiveSoundRecorder1_RecordingPaused()
On Error GoTo ErrorHandler
    
    editorActionIs = "record paused"
    asxRecord.Caption = "paused"
    
    showPause True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingPaused: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingResumed()
On Error GoTo ErrorHandler

    editorActionIs = "record"
    asxRecord.Caption = "record"
    
    showPause False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingResumed: " & Err.Number)
End Sub


Private Sub ActiveSoundRecorder1_RecordingStopped(ByVal bResult As ACTIVESOUNDRECORDERLib.enumBoolean)
On Error GoTo ErrorHandler

    ' force loading the recording session into the editor
    TimerRecordingDone.Enabled = True

    CommandStartRec.Visible = True
    CommandStop.Visible = False
    
    CommandPlay.Visible = True
    commandPlaySelection.Visible = True
    
    commandGotoStart.Visible = True
    commandGoToEnd.Visible = True
    
    'lblPosition.TextColor = &HFF00&
    
    editorActionIs = "record stopped"
    
    editedIs = True
    
    showPause False
    
    asxRecord.Visible = False
    
    LevelMeter1.Level = 1
    LevelMeter2.Level = 1
    
    trackerAction_CreateCommandAndSendToApplication "TRANSFER_rec_sto"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingStopped: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_VUMeterValueChange(ByVal nPeakLeft As Integer, ByVal nPeakRight As Integer)
On Error GoTo ErrorHandler

     LevelMeter1.Level = nPeakLeft / 327
     LevelMeter2.Level = nPeakRight / 327
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_VUMeterValueChange: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** ActiveSoundRecorder2
'************************************************************************************************************
'************************************************************************************************************

Private Sub ActiveSoundRecorder2_RecordingStarted()
On Error GoTo ErrorHandler
    
    'addLogEvent "Recorder2 start record"
    
    If recordCalledFromFadeEditor = True Then
        'editorActionIs = "record"
        
        'remoteCommandIS = "|WSKPL|vokb|"
        'sendCommandToPlayer
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder2_RecordingStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder2_RecordingStopped(ByVal bResult As ACTIVESOUNDRECORDERLib.enumBoolean)
On Error GoTo ErrorHandler
    
    'editorActionIs = "record stopped"
    
    'Call SaveTempFileToDatabase
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder2_RecordingStopped: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder2_VUMeterValueChange(ByVal nPeakLeft As Integer, ByVal nPeakRight As Integer)
On Error GoTo ErrorHandler
    
    'if recordCalledFromFadeEditor = True Then
        'LevelMeter1.Level = nPeakLeft / 327
        'LevelMeter2.Level = nPeakRight / 327
    'End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder2_VUMeterValueChange: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder2_RecordingDuration(ByVal nDuration As Long)
On Error GoTo ErrorHandler

    'If recordCalledFromFadeEditor = True Then asxRecordDisplay.Caption = ActiveSoundRecorder2.GetFormattedTime(nDuration, BOOL_TRUE, BOOL_TRUE)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingDuration: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** Editor timers
'************************************************************************************************************
'************************************************************************************************************
Private Sub TimerRecordingDone_Timer()
On Error GoTo ErrorHandler

    TimerRecordingDone.Enabled = False
    
    ' check if the latest recording session must replace or appended to the previous editing session
    If m_bRecAppendMode = True Then
        ' append mode
        ActiveSoundEditor1.SetLoadingMode LOAD_MODE_APPEND
    Else
        ' discard previous editing session and start a new one
        ActiveSoundEditor1.SetLoadingMode LOAD_MODE_NEW
    End If
    
    ' load recorded sound inside the editor
    ActiveSoundEditor1.LoadSoundFromRecordingSession ActiveSoundRecorder1.hWnd

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TimerRecordingDone_Timer: " & Err.Number)
End Sub

Private Sub TimerReload_Timer()
On Error GoTo ErrorHandler

    ' reset the timer
    TimerReload.Enabled = False
    
    ' check if the song was loaded from a previous recording session
    If ActiveSoundRecorder1.RecordedSound.GetDuration() > 0 Then
        ' free recorder contents
        ActiveSoundRecorder1.RecordedSound.FreeMemory
    End If
    
    ' display updated sound duration
    Dim nDurationInMs As Long
    nDurationInMs = ActiveSoundEditor1.GetSoundDuration()
    If nDurationInMs = 0 Then
        
        ' the whole song was deleted, let's free all
        ActiveSoundEditor1.closeSound
        
        ' reset formatted strings
        setSelectionPosition 0, 0, 0
        
        Exit Sub
    End If
    
    
    If nDurationInMs < 60000 Then
        ActiveSoundEditor1.SetStoreMode (STORE_MODE_MEMORY_BUFFER)
    Else
        ActiveSoundEditor1.SetStoreMode (STORE_MODE_TEMP_FILE)
    End If
    
    
    setMainCursorPosition nDurationInMs
    
    DoEvents
        
    ' request full waveform analysis using default resolution
    ' (resolution chan be changed through the "Tools/Waveform analyzer settings" menu item)
    ActiveSoundEditor1.WaveformAnalyzer.AnalyzeFullSound
    displayCuePointsFromArray
    
'    DoEvents
'
'    ' some debugging message
    Dim nStoreMode As enumStoreModes
    nStoreMode = ActiveSoundEditor1.GetStoreMode()
    If nStoreMode = STORE_MODE_MEMORY_BUFFER Then
       Debug.Print "memory buffer total size is " & ActiveSoundEditor1.GetMemorySize() & " bytes" & Chr$(13) & Chr$(10)
    ElseIf nStoreMode = STORE_MODE_TEMP_FILE Then
        Debug.Print "temporary file whose pathname is " & ActiveSoundEditor1.GetTempFilePathname()
        Debug.Print "and whose size is " & ActiveSoundEditor1.GetTempFileSize() & " bytes" & Chr$(13) & Chr$(10)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TimerReload_Timer: " & Err.Number)
End Sub

Private Sub TimerDisplayWaveform_Timer()
On Error GoTo ErrorHandler
     
    TimerDisplayWaveform.Enabled = False
    
    ' if it is not a newly loaded file
    If displayRangeStartPreserve > 0 Then
        ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange displayRangeStartPreserve, displayRangeToPreserve
    Else
        ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange 0, -1
    End If
    
    'addLogEvent "TimerDisplayWaveform: " & Bool_EffectProcessed
    
    If Bool_EffectProcessed = True Then
        Bool_EffectProcessed = False
        ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, displayEffectRangeStartPreserve, displayEffectRangeEndToPreserve
    Else
        ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, m_nMousePressPos, m_nMousePressPos
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TimerDisplayWaveform_Timer: " & Err.Number)
End Sub

Private Sub TimerPlaybackPos_Timer(ByVal Milliseconds As Long)
On Error GoTo ErrorHandler
    
    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    Dim duration As Long
    Dim nPosition As Long
    
    nPosition = ActiveSoundEditor1.GetPlaybackPosition()
      
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    duration = ActiveSoundEditor1.GetSoundDuration()
    
    Dim nFinalPosition As Long
    If Not bSelectionAvailable = BOOL_TRUE Then
        nFinalPosition = duration
    Else
        nFinalPosition = nEndSelectionInMs
    End If
    
    If nPosition > (duration - 1000) Then scrollCanStart = False

    If nPosition > displayRangeEnd Then
        scrollCanStart = True
    Else
        scrollCanStart = False
    End If
    
    setMainCursorPosition nPosition
    
    If nFinalPosition = 0 Then
        Exit Sub
    End If
    
    If scrollCanStart = True Then
        If (nPosition + displayRangeDuration) < duration Then
            ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange nPosition - displayRangeDuration + displayRangeDuration, nPosition + displayRangeDuration
        Else
            ' solve danko radio issue at the end of track
            ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange duration - displayRangeDuration, duration
        End If
        'ActiveSoundEditor1.WaveformAnalyzer.Scroll 1
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TimerPlaybackPos_Timer: " & Err.Number)
End Sub


'************************************************************************************************************
'************************************************************************************************************
'*** waveform events
'************************************************************************************************************
'************************************************************************************************************
'Private Sub ActiveSoundEditor1_DragDrop(Source As Control, X As Single, Y As Single)
'On Error GoTo ErrorHandler
'
'    MsgBox ""
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_DragDrop: " & Err.Number)
'End Sub
'***********************************************************************************
'*** WAVEFORM PLAY STOP EVENTS
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundPlaybackPlaying()
On Error GoTo ErrorHandler

    
    'commandPlay.Visible = False
    'commandPlaySelection.Visible = False
    CommandStartRec.Visible = False
    
    commandGotoStart.Visible = False
    commandGoToEnd.Visible = False
    
    CommandStop.Visible = True
    
    editorActionIs = "play"
    
    asxRecord.Caption = "play"
    asxRecord.backColor = &HFF0000
    asxRecord.Visible = True
    
    scrollCanStart = False
    
    showPause False
    
    trackerAction_CreateCommandAndSendToApplication "TRANSFER_pfl_sta"
    
    TimerPlaybackPos.Enabled = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackPlaying: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundPlaybackStopped()
On Error GoTo ErrorHandler

    TimerPlaybackPos.Enabled = False
    editorActionIs = "stop"
    
    CommandPlay.Visible = True
    commandPlaySelection.Visible = True
    CommandStartRec.Visible = True
    
    commandGotoStart.Visible = True
    commandGoToEnd.Visible = True
    
    asxRecord.Visible = False
    
    showPause False
    
    scrollCanStart = False
    
    trackerAction_CreateCommandAndSendToApplication "TRANSFER_pfl_sto"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackStopped: " & Err.Number)
End Sub


Private Sub ActiveSoundEditor1_SoundPlaybackDone()
On Error GoTo ErrorHandler

    TimerPlaybackPos.Enabled = False
    
    editorActionIs = "playback done"
    
    asxRecord.Visible = False
    
    CommandPlay.Visible = True
    commandPlaySelection.Visible = True
    CommandStartRec.Visible = True
    
    commandGotoStart.Visible = True
    commandGoToEnd.Visible = True
    
    scrollCanStart = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackDone: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundPlaybackPaused()
On Error GoTo ErrorHandler

    editorActionIs = "playback paused"
    asxRecord.Caption = "paused"
    asxRecord.backColor = &HFF0000
    asxRecord.Visible = True
    
    TimerPlaybackPos.Enabled = False
    showPause True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackPaused: " & Err.Number)
End Sub

Private Sub showPause(toEnable As Boolean)
On Error GoTo ErrorHandler
    
    tmrPause.Enabled = toEnable
    If toEnable = False Then lblPosition.Visible = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "showPause: " & Err.Number)
End Sub

Private Sub tmrPause_Timer()
On Error GoTo ErrorHandler
    
    lblPosition.Visible = Not lblPosition.Visible
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrPause_Timer: " & Err.Number)
End Sub

'***********************************************************************************
'*** LOAD
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundLoadingStarted()
On Error GoTo ErrorHandler

    'asxStatusEditor.Caption = "Loading... 0%"
    lblActivity.Caption = "Loading... 0%"
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    pgbVoiceEditor.Visible = True
    pctEditorActivity.Visible = True
    pctEditorActivity.ZOrder 0
    pgbVoiceEditor.Refresh
    'asxStatusEditor.Refresh
    pctEditorActivity.Refresh
    
    
    
    editorActionIs = "loading"
    
    Screen.MousePointer = vbHourglass
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundLoadingStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundLoadingPerc(ByVal nPercentage As Integer)
On Error GoTo ErrorHandler

    If pgbVoiceEditor.value = nPercentage Then
        ' no change
        Exit Sub
    End If
    
    pgbVoiceEditor.value = nPercentage
    'asxStatusEditor.Caption = "Loading... " & nPercentage & "%"
    pgbVoiceEditor.Refresh
    'asxStatusEditor.Refresh
    
    pctEditorActivity.Visible = True
    lblActivity.Caption = "Loading... " & nPercentage & "%"
    'LevelMeter3.Level = nPercentage
    
    editorActionIs = "loading"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundLoadingPerc: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundLoadingDone(ByVal bResult As ACTIVESOUNDEDITORLib.enumBoolean)
On Error GoTo ErrorHandler
    
    
    'asxStatusEditor.Caption = "" 'Status: Idle"
    'asxStatusEditor.Refresh
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    
    If bResult = BOOL_FALSE Then
        ErrorLogWrite "", "cannot complete loading: " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
        ActiveSoundEditor1.closeSound
    End If
    
    ActiveSoundEditor1.WaveformAnalyzer.Show BOOL_TRUE
    
     
    editorActionIs = "loading done"
            
    ' force analysis of the loaded sound
    TimerReload.Enabled = True
    
    ' reset buttons
    btnSaveToRadio(0).backColor = &H8000000F
    btnSaveToRadio(1).backColor = &H8000000F
    btnSaveToRadio(2).backColor = &H8000000F
    btnSaveToRadio(3).backColor = &H8000000F
    
    Screen.MousePointer = vbDefault
    
    initEffectsByLoadedSound
    
    
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundLoadingDone: " & Err.Number)
End Sub

'***********************************************************************************
'*** WAVEFORM DISPLAY
'***********************************************************************************
Private Sub ActiveSoundEditor1_DragDrop(Source As Control, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    'Debug.Print Source.name
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_DragDrop: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalysisStart()
On Error GoTo ErrorHandler

    'asxStatusEditor.Caption = "Status: Analyzing waveform..."
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    pgbVoiceEditor.Visible = True
    pctEditorActivity.Visible = True
    
    
    'Debug.Print "WaveAnalysisStart"
    
    editorActionIs = "build waveform"

    pgbVoiceEditor.Refresh
    'asxStatusEditor.Refresh

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalysisStart: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalysisPerc(ByVal nPercentage As Integer)
On Error GoTo ErrorHandler
    
    If nPercentage > 0 And nPercentage < 100 Then
        pgbVoiceEditor.value = nPercentage
        lblActivity.Caption = "Build waveform... " & nPercentage & "%"
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalysisStart: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalysisDone(ByVal nTotalPeaksDetected As Long, ByVal fPeakDurationInMs As Single, ByVal nMaxPeakLeft As Long, ByVal nMaxPeakRight As Long)
On Error GoTo ErrorHandler
 
    'Debug.Print "WaveAnalysisDone"
    
    lblSelection(3).Caption = GetShortTimeWithMS(ActiveSoundEditor1.GetSoundDuration)
    
    editorActionIs = ""

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalysisDone: " & Err.Description)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalysisStop(ByVal nTotalPeaksDetected As Long, ByVal fPeakDurationInMs As Single)
On Error GoTo ErrorHandler

    ' force a refresh of the waveform analyzer
    TimerDisplayWaveform.Enabled = True
        
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    'asxStatusEditor.Caption = "" 'Idle"
    
    'Debug.Print "WaveAnalysisStop"
    
    editorActionIs = "display waveform"

    CommandPlay.Enabled = True
    'CommandPause.Enabled = True
    CommandStop.Enabled = True
    
    If creatingTeasers = True Then
        teaserIndex = teaserIndex + 1
        If teaserIndex <= teaserMaxIndex Then
            tmrTeasers.Enabled = True
        Else
            pgbTeasers.Visible = False
            creatingTeasers = False
            ' reset teasermode
            Call ActiveSoundEditor1.SetLoadingRange(0, -1)
        End If
    ElseIf creatingUnderlay = True Then
        creatingUnderlay = False
        tmrReduceToRange.Enabled = True
        If teaserMaxIndex > -1 Then creatingTeasers = True
    Else
        If pgbTeasers.Visible = True Then pgbTeasers.Visible = False
        
        'If m_nMousePressPos > 0 Then ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, m_nMousePressPos, m_nMousePressPos
    End If
      
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalysisStop: " & Err.Number)
End Sub

'***********************************************************************************
'*** WAVEFORM ACTIONS
'***********************************************************************************
Private Sub ActiveSoundEditor1_WaveAnalyzerMouseNotification(ByVal nAction As ACTIVESOUNDEDITORLib.enumMouseActions, ByVal nFlags As Long, ByVal Xpos As Long, ByVal Ypos As Long, ByVal nPressPosInPix As Long, ByVal nPressPosInMs As Long)
On Error GoTo ErrorHandler
    
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    
    If nAction = 3 Then
        'ActiveSoundEditor1.WaveformAnalyzer
        If (Not cuePointPositionArray) = True Then
            
            ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
            If bSelectionAvailable = BOOL_TRUE And nBeginSelectionInMs <> nEndSelectionInMs Then
                ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, nPressPosInMs, nPressPosInMs
                pctLeft.SetFocus
            Else
                btnSelectAll_Click
            End If
            
        Else
            highlightThisCueRange nPressPosInMs
        End If
    End If
        'MsgBox "voilááá mûködik"
    
    'Debug.Print "" & nAction & " " & nFlags

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerMouseNotification: " & Err.Description)
End Sub




Private Sub ActiveSoundEditor1_WaveAnalyzerMouseAction(ByVal nAction As ACTIVESOUNDEDITORLib.enumMouseActions, ByVal nFlags As Long, ByVal nPressPosInPix As Long, ByVal nPressPosInMs As Long)
On Error GoTo ErrorHandler
    
    ' added 090717 for smart zoom
    ' added 090731 MOUSE_ACTION_RIGHT_DOWN added for play and stop
    
     selScroll = "editor"
     'Exit Sub
     
     'AdminWrite "" & nAction & " " & nFlags & " " & editorActionIs
      
    ' startPos is from ActiveSoundEditor1_WaveAnalyzerSelectionChange, pecause nPressPosInMs is endPos!!!
    
    ' only 2 mouse events
    
    Select Case nAction
'        cntTopButtons
        Case MOUSE_ACTION_LEFT_DOWN
            'AdminWrite "MOUSE_ACTION_LEFT_DOWN"
            If editorActionIs = "play" Then
                Call CommandStop_Click
            End If
        Case MOUSE_ACTION_LEFT_CLICK
            
            'important!!!!
            'store mouse position for scroll
            m_nMousePressPos = startPos
            If displayRangeDuration > startPos Then
                m_nMousePressDiff = startPos / displayRangeDuration
            Else
'                'm_nMousePressDiff = displayRangeStart / displayRangeDuration
'    '            Debug.Print "__________________"
            End If
'
'            If m_nMousePressPos > 0 Then
'                'If teaserFileExist = True Then btnTeaserPosition.Enabled = True
'            Else
'                'btnTeaserPosition.Enabled = False
'            End If
            
            'pctLeft.SetFocus
        Case MOUSE_ACTION_RIGHT_DOWN
            'AdminWrite "MOUSE_ACTION_RIGHT_DOWN"
            
            If ActiveSoundEditor1.GetSoundDuration > 0 Then Call CommandPlaySelection_Click
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerMouseAction: " & Err.Description & " " & Erl)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalyzerDisplayRangeChange(ByVal nBeginPosInMs As Long, ByVal nEndPosInMs As Long)
On Error GoTo ErrorHandler
    
    Dim durationMiddleLeft As Long
    Dim durationMiddleRight As Long
    Dim setBeginPos As Long
    Dim setEndPos As Long
    
    Dim soundLength As Long
    
    displayRangeStart = nBeginPosInMs
    displayRangeEnd = nEndPosInMs
    displayRangeDuration = nEndPosInMs - nBeginPosInMs
    
    If isZoomed = True Then
        isZoomed = False

        durationMiddleLeft = displayRangeDuration * m_nMousePressDiff
        durationMiddleRight = displayRangeDuration * (1 - m_nMousePressDiff)
        
        setBeginPos = m_nMousePressPos - durationMiddleLeft
        setEndPos = m_nMousePressPos + durationMiddleRight
 
        soundLength = ActiveSoundEditor1.GetSoundDuration
        If setBeginPos < 0 Then
            'Debug.Print "case1"
            ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange 0, soundLength
            m_nMousePressPos = startPos
            If displayRangeDuration > startPos Then m_nMousePressDiff = startPos / displayRangeDuration
        Else
            If setEndPos > soundLength Then
                'Debug.Print "case2"
                setBeginPos = soundLength - displayRangeDuration
                setEndPos = soundLength
                ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange soundLength - displayRangeDuration, soundLength
            Else
                'Debug.Print "case3"
                ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange setBeginPos, setEndPos
            End If
        End If
        
        displayRangeStart = setBeginPos
        displayRangeEnd = setEndPos
        displayRangeDuration = setEndPos - setBeginPos
    End If
    
    setViewPosition displayRangeStart, displayRangeEnd, displayRangeDuration
 
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerDisplayRangeChange: " & Err.Description & " " & Erl)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalyzerSelectionChange(ByVal bSelectionAvailable As ACTIVESOUNDEDITORLib.enumBoolean, ByVal nBeginPosInMs As Long, ByVal nEndPosInMs As Long)
On Error GoTo ErrorHandler

    startPos = nBeginPosInMs
    endPos = nEndPosInMs
    
    Dim soundLength As Long
    
    soundLength = ActiveSoundEditor1.GetSoundDuration
    
    If editorActionIs = "playback paused" Then selectionChangedOnPause = True
   
    If bSelectionAvailable = BOOL_TRUE Then
        ' check if this is not only a position selection
        If nEndPosInMs - nBeginPosInMs > 0 Then
            '!!! cmdDeselect.Enabled = True
            ' selection can be played
            'commandPlaySelection.Visible = True
            
            txtTempoLengthNow.text = GetTimeWithMS(endPos - startPos)
            txtTempoLengthNow.Tag = endPos - startPos
            
        Else
            '!!! cmdDeselect.Enabled = False
            ' selection cannot be played because it's simply a position selection
            'commandPlaySelection.Visible = False 'True
            txtTempoLengthNow.text = GetTimeWithMS(soundLength)
            txtTempoLengthNow.Tag = soundLength
            
        End If
        
        ' display formatted strings
        ' selection beginning, end selection
        setSelectionPosition nBeginPosInMs, nEndPosInMs, nEndPosInMs - nBeginPosInMs
        'setMainCursorPosition nEndPosInMs
        setMainCursorPosition nBeginPosInMs
        
        'Debug.Print "case"
    Else
        'commandPlaySelection.Visible = False
        ' selection beginning, end selection
        ' display formatted strings
        '!!! cmdDeselect.Enabled = False
        
        txtTempoLengthNow.text = GetTimeWithMS(soundLength)
        txtTempoLengthNow.Tag = soundLength
        
        setSelectionPosition 0, 0, 0
    End If
        
    
    txtTempoLengthAfter.text = txtTempoLengthNow.text
    mboTempoLengthAfter.text = txtTempoLengthNow.text
    
'    If (endPos - startPos) > 0 Then
'        optSelectedRange(0).value = True
'        optSelectedRange(1).value = False
'    Else
'        optSelectedRange(0).value = False
'        optSelectedRange(1).value = True
'    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerSelectionChange: " & Err.Description & " " & Erl)
End Sub

'***********************************************************************************
'*** WAVEFORM EDIT
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundEditStarted(ByVal nCommand As ACTIVESOUNDEDITORLib.enumSoundEditCommands)
On Error GoTo ErrorHandler

    'asxStatusEditor.Caption = "Editing...  0%"
    editorActionIs = "edit"
    
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    pgbVoiceEditor.Visible = True

    pgbVoiceEditor.Refresh
    'asxStatusEditor.Refresh
    
    pctEditorActivity.Visible = True
    lblActivity.Caption = "Editing...  0%"
    pctEditorActivity.Refresh
    
    Screen.MousePointer = vbHourglass
    
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundEditStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundEditPerc(ByVal nCommand As ACTIVESOUNDEDITORLib.enumSoundEditCommands, ByVal nPercentage As Integer)
On Error GoTo ErrorHandler

    editorActionIs = "edit"
    
    'Debug.Print nPercentage
    
    If pgbVoiceEditor.value = nPercentage Then
        ' no change
        Exit Sub
    End If
    
    pgbVoiceEditor.value = nPercentage
    'asxStatusEditor.Caption = "Editing... " & nPercentage & "%"
    lblActivity.Caption = "Editing... " & nPercentage & "%"
     
    pgbVoiceEditor.Refresh
    'asxStatusEditor.Refresh

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundEditPerc: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundEditDone(ByVal nCommand As ACTIVESOUNDEDITORLib.enumSoundEditCommands, ByVal bResult As ACTIVESOUNDEDITORLib.enumBoolean)
On Error GoTo ErrorHandler
    
    
    'asxStatusEditor.Caption = "" '"Status: Idle"
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    
    editorActionIs = "edit done"

    If bResult = BOOL_TRUE Then
        displayRangeStartPreserve = displayRangeStart
        displayRangeToPreserve = displayRangeStart + displayRangeDuration
        
        'Debug.Print editedWas
        If editedRangeStart > 0 Or editedRangeEnd > 0 Then
            actualizeCuePoints
        End If

        ' success, force a new analysis of the recorded sound
        TimerReload.Enabled = True
    End If
    
    Screen.MousePointer = vbDefault
    
    If ActiveSoundEditor1.GetSoundDuration > 0 Then editedIs = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundEditDone: " & Err.Number)
End Sub

'***********************************************************************************
'*** WAVEFORM SAVE
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundExportStarted()
On Error GoTo ErrorHandler

    'asxStatusEditor.Caption = "Saving... 0%"
    lblActivity.Caption = "Saving... 0%"
    editorActionIs = "saving"
    pgbVoiceEditor.Visible = True
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    
    pctEditorActivity.Visible = True
    
    Screen.MousePointer = vbHourglass
    DoEvents
    
    'addLogEvent "SoundSaveStarted: " & GetTickCount
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundExportStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundExportPerc(ByVal nPercentage As Long)
On Error GoTo ErrorHandler
    
    DoEvents
    
    'addLogEvent "SoundExportPerc: " & nPercentage
    
    If nPercentage > 0 And nPercentage < 100 Then
        'asxStatusEditor.Caption = "Saving... " & nPercentage & "%"
        pgbVoiceEditor.value = nPercentage
        pgbVoiceEditor.Refresh
        
        lblActivity.Caption = "Saving... " & nPercentage & "%"
        'LevelMeter3.Level = nPercentage
    
        'editorActionIs = "saving"
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundExportPerc: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundExportDone(ByVal nResult As ACTIVESOUNDEDITORLib.enumErrorCodes)
On Error GoTo ErrorHandler
    
    Dim voiceID As Long
    Dim voiceMsLength As Long
    Dim updateCommand As String
    'addLogEvent "SoundSaveDone"
    
    DoEvents
    
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    
    editorActionIs = "saving done"
    pctEditorActivity.Visible = False
    
    DoEvents
    
    If nResult <> ERR_NOERROR Then
        ErrorLogWrite "", "Export failed with the following error code: " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
        Call ErrorLogWrite("ERR", "Sound export error: " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError))
        Screen.MousePointer = vbDefault
        Exit Sub
        editedIs = False
    Else
        updateCommand = "TRANSFER_ulength" & "_+_" & "V" & "_+_" & selVoiceID & "_+_" & ActiveSoundEditor1.GetSoundDuration
        SendBrowserText updateCommand
    End If
    
    pctEditorActivity.Visible = True
    pctEditorActivity.Visible = False
    
    ' any further is update
    updatedVoice = True

    Screen.MousePointer = vbDefault
    
    editedIs = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundExportDone: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'************************************************************************************************************
'*** EFFECTS
'************************************************************************************************************
'************************************************************************************************************
'************************************************************************************************************
Private Sub initEffectsByLoadedSound()
On Error GoTo ErrorHandler

    If ActiveSoundEditor1.GetChannels() = 2 Then
        'FrameChannels.Enabled = True
        'OptionBoth.value = True
    Else
        'FrameChannels.Enabled = False
        'OptionBoth.Enabled = False
        'OptionLeft.Enabled = False
        'OptionRight.Enabled = False
    End If
    
    initEqualizer

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initEffectsByLoadedSound: " & Err.Number)
End Sub

'Private Sub sldVolume_DblClick()
'On Error GoTo ErrorHandler
'
'    sldVolume.value = 100
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "sldVolume_Change: " & Err.Number)
'End Sub

Private Sub txtInputVolume_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler
     
    txtInputVolume.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtInputVolume_KeyPress: " & Err.Number)
End Sub

Private Sub asxVolumePercent_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    With txtUserVolume
        .top = asxVolumePercent(Index).top
        .Left = asxVolumePercent(Index).Left
        .Width = asxVolumePercent(Index).Width
        .Visible = True
        .ZOrder 0
        .text = Replace(LCase(asxVolumePercent(Index).Caption), "db", "")
        .Tag = Index
        dontExit = True
    End With
    
    selectAllIfEffectWanted
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "asxVolumePercent_Left_DblClick: " & Err.Number)
End Sub

Private Sub txtUserVolume_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler
    
    If KeyAscii = 13 Then
        performChangeUserVolume checkNumeric(txtUserVolume.text)
        
    ElseIf KeyAscii = 27 Then
        txtUserVolume.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtUserVolume_Change: " & Err.Number)
End Sub

Private Sub performChangeUserVolume(selVolume As Single)
On Error GoTo ErrorHandler
    
    
    
    If txtUserVolume.Tag = 1 Then
        txtEff_Volume(1).text = SetVolumeRecEditor(selVolume)
        If volumeIsLocked = True Then txtEff_Volume(2).text = txtEff_Volume(1).text
    Else
        txtEff_Volume(2).text = SetVolumeRecEditor(selVolume)
        If volumeIsLocked = True Then txtEff_Volume(1).text = txtEff_Volume(2).text
    End If
    
    txtUserVolume.Visible = False
    cmdEffects_Volume_Click
    dontExit = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "performChangeUserVolume: " & Err.Number)
End Sub

Private Function SetVolumeRecEditor(dbVolume As Single) As Integer
On Error GoTo ErrorHandler

    Dim newVolume As Integer
    
    If dbVolume <= -20 Then
        SetVolumeRecEditor = 0
        Exit Function
    End If
    
    
    newVolume = (10 ^ (dbVolume / 20)) * 100
    
    If newVolume < 0 Then newVolume = 0
    'If newVolume > 100 Then newVolume = 100
    
    SetVolumeRecEditor = newVolume
    
    'WriteLog "SetVolumeFromFloat: " & dbVolume & " " & newVolume
    
Exit Function
ErrorHandler:
    SetVolumeRecEditor = 100 '50
End Function

Private Sub txtEff_Volume_Change(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim thisVolume As Integer
    
    thisVolume = checkNumeric(txtEff_Volume(Index).text)
    'SetVolumeBack100Base
    
    asxVolumePercent(Index).Caption = SetVolumeBackString100Base(thisVolume) ' & " (" & thisVolume & " %)"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtEff_Volume_Change" & Err.Number)
End Sub


Private Sub sldVolume_Left_Change()
On Error GoTo ErrorHandler
      
    txtEff_Volume(1).text = sldVolume_Left.value - 200
    Amp3dj1.StreamVolumeSet 0, sldVolume_Left.value - 200, SCALE_LINEAR 'SCALE_LOG
    
    
'    Private Sub SliderVolume1_Scroll()
'    SliderVolume1.text = 100 - SliderVolume1.value
'    Amp3dj1.StreamVolumeSet Player_1, 100 - SliderVolume1.value, SCALE_LINEAR
'End Sub

    Amp3dj1.StreamVolumeSet 0, sldVolume_Left.value - 200, SCALE_LINEAR
        

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Left_Change: " & Err.Number)
End Sub

Private Sub sldVolume_Left_Scroll()
On Error GoTo ErrorHandler

    sldVolume_Left_Change
    
    If volumeIsLocked = True Then
        sldVolume_Right.value = sldVolume_Left.value
    Else
        volumeIs = "left"
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Left_Scroll: " & Err.Number)
End Sub

Private Sub sldVolume_Left_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    cmdEffects_Volume_Click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Left_MouseUp: " & Err.Number)
End Sub

Private Sub sldVolume_Right_Change()
On Error GoTo ErrorHandler
      
    txtEff_Volume(2).text = sldVolume_Right.value - 200
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Right_Change: " & Err.Number)
End Sub

Private Sub sldVolume_Right_Scroll()
On Error GoTo ErrorHandler

    sldVolume_Right_Change
    
    If volumeIsLocked = True Then
        sldVolume_Left.value = sldVolume_Right.value
    Else
        volumeIs = "right"
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Left_Scroll: " & Err.Number)
End Sub

Private Sub sldVolume_Right_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    cmdEffects_Volume_Click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldVolume_Left_MouseUp: " & Err.Number)
End Sub


Private Sub cmdEffects_Volume_Click()
On Error GoTo ErrorHandler
    
    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim m_nAffectedChannels As enumChannels
    
    Dim applyVolume As Integer
    
    
    If checkIsEditorActionOn("EffectsOK") = True Or checkIsTeaserActionOn("EffectsOK") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
    
    
    Bool_EffectProcessed = True
    
    'm_nAffectedChannels = CHANNELS_BOTH
    
    If volumeIsLocked = True Then
        m_nAffectedChannels = CHANNELS_BOTH
        applyVolume = checkNumeric(txtEff_Volume(1).text)
    ElseIf volumeIs = Left Then
        m_nAffectedChannels = CHANNELS_LEFT
        applyVolume = checkNumeric(txtEff_Volume(1).text)
    ElseIf volumeIs = "right" Then
        m_nAffectedChannels = CHANNELS_RIGHT
        applyVolume = checkNumeric(txtEff_Volume(2).text)
    End If
    
    Debug.Print "applyVolume: " & applyVolume
    
    GetSelectedRange nBeginSelectionInMs, nEndSelectionInMs
    Bool_EffectProcessed = True
     
    displayEffectRangeStartPreserve = nBeginSelectionInMs
    displayEffectRangeEndToPreserve = nEndSelectionInMs
    
    ' apply flat volume on selected range
    ActiveSoundEditor1.Effects.VolumeFlatApply nBeginSelectionInMs, nEndSelectionInMs, m_nAffectedChannels, applyVolume, SCALE_LINEAR
    
    'If applyVolume = 0 Then txtEff_Volume.text = 0
    sldVolume_Left.value = 300
    sldVolume_Right.value = 300
    
    'Call LogWrite("Apply Effect", "set volume to: " & applyVolume, "")
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_Volume_Click: " & Err.Number)
End Sub

Private Sub sldNormalize1_Change()
On Error GoTo ErrorHandler
      
    asxPanel1.Tag = sldNormalize1.value
    asxPanel1.Caption = SetVolumeBackString100Base(sldNormalize1.value)
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize1_Change: " & Err.Number)
End Sub

Private Sub sldNormalize1_Scroll()
On Error GoTo ErrorHandler

    sldNormalize1_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize1_Scroll: " & Err.Number)
End Sub

Private Sub sldNormalize2_Change()
On Error GoTo ErrorHandler
      
    asxPanel2.Tag = sldNormalize2.value
    asxPanel2.Caption = SetVolumeBackString100Base(sldNormalize2.value)
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize1_Change: " & Err.Number)
End Sub

Private Sub sldNormalize2_Scroll()
On Error GoTo ErrorHandler

    sldNormalize2_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize2_Scroll: " & Err.Number)
End Sub

Private Sub sldNormalize3_Change()
On Error GoTo ErrorHandler
      
    asxPanel3.Tag = sldNormalize3.value
    asxPanel3.Caption = SetVolumeBackString100Base(sldNormalize3.value)
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize1_Change: " & Err.Number)
End Sub

Private Sub sldNormalize3_Scroll()
On Error GoTo ErrorHandler

    sldNormalize3_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldNormalize3_Scroll: " & Err.Number)
End Sub

Private Sub cmdEffects_Normalize_Click()
On Error GoTo ErrorHandler
    
    
    
    
    ' check if we have a selected range
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    If Amp3dj1.GetPlayerStatus(0) = SOUND_PLAYING Or Amp3dj1.GetPlayerStatus(0) = SOUND_BUFFERING Then
        Amp3dj1.StopSound 0
    End If
    
    If ActiveSoundEditor1.GetPlaybackStatus = 1 Or ActiveSoundEditor1.GetPlaybackStatus = 2 Then
        ActiveSoundEditor1.StopSound
    End If
    
    
'    Select Case editorActionIs
'
'        Case "build waveform", "display waveform"
'            ErrorLogWrite "", "can't play during waveform build"
'            pctLeft.SetFocus
'            Exit Sub
'        Case "edit"
'            ErrorLogWrite "", "can't play during edit"
'            pctLeft.SetFocus
'            Exit Sub
'        Case "isrecording"
'            ErrorLogWrite "", "can't play during recording"
'            pctLeft.SetFocus
'            Exit Sub
'        Case "saving"
'            ErrorLogWrite "", "can't play during save"
'            pctLeft.SetFocus
'            Exit Sub
'        Case "loading"
'            ErrorLogWrite "", "can't play during loading"
'            pctLeft.SetFocus
'            Exit Sub
'    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        ErrorLogWrite "", "can't play during creating Teasers"
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
'    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
'
'    If bSelectionAvailable = BOOL_TRUE And nBeginSelectionInMs <> nEndSelectionInMs Then
'        ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, nPressPosInMs, nPressPosInMs
'        pctLeft.SetFocus
'    Else
'        btnSelectAll_Click
'    End If
    
    
    GetSelectedRange nBeginSelectionInMs, nEndSelectionInMs
    
    Bool_EffectProcessed = True
    
    displayEffectRangeStartPreserve = nBeginSelectionInMs
    displayEffectRangeEndToPreserve = nEndSelectionInMs
    
    ' apply normalization
    'ActiveSoundEditor1.Effects.NormalizationSimpleApply nBeginSelectionInMs, nEndSelectionInMs
    
    ActiveSoundEditor1.Effects.NormalizationAdvancedApply nBeginSelectionInMs, nEndSelectionInMs, _
                asxPanel1.Tag, asxPanel2.Tag, asxPanel3.Tag, True ', bRemoveDCOffset
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_Volume_Click: " & Err.Number)
End Sub

Private Sub cmdEffects_InsertSilence_Click()
On Error GoTo ErrorHandler
    
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim applySilence As Long
    
    applySilence = checkLongNumeric(txtEff_InsertSilence.text)
    
    If applySilence = 0 Then Exit Sub
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    ' remove the actual selection
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, 0, 0
    
    ' insert the requested silence
    If bSelectionAvailable = BOOL_TRUE Then
        ActiveSoundEditor1.InsertSilence nBeginSelectionInMs, applySilence
    Else
        ActiveSoundEditor1.InsertSilence 0, applySilence
    End If
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_InsertSilence_Click: " & Err.Number)
End Sub

Private Sub txtEff_RemoveSilence_Treshold_Validate(Cancel As Boolean)
On Error GoTo ErrorHandler
    
    Dim value As Integer
    
    value = checkNumeric(txtEff_RemoveSilence_Treshold.text)
    
    If value <= 0 Then value = 1
    If value > 100 Then value = 100
    
    txtEff_RemoveSilence_Treshold.text = value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtEff_RemoveSilence_Treshold_Validate: " & Err.Number)
End Sub

Private Sub cmdEffects_RemoveSilence_Click()
On Error GoTo ErrorHandler
    
    ' check if we have a selected range
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim SilenceThreshold  As Long
    Dim SilenceMinLength As Long
    
    SilenceThreshold = checkLongNumeric(txtEff_RemoveSilence_Treshold.text) * 327
    If SilenceThreshold > 32767 Then SilenceThreshold = 32767
    SilenceMinLength = checkLongNumeric(txtEff_RemoveSilence_MinLenght.text)
    
    
    GetSelectedRange nBeginSelectionInMs, nEndSelectionInMs
        
    ' remove silence
    ActiveSoundEditor1.RemoveSilence nBeginSelectionInMs, nEndSelectionInMs, _
                        SilenceThreshold, SilenceMinLength
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_RemoveSilence_Click: " & Err.Number)
End Sub


'Private Sub sldTempo_DblClick()
'On Error GoTo ErrorHandler
'
'    sldTempo.value = 0
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "sldTempo_Change: " & Err.Number)
'End Sub

Private Sub txtTempoLengthAfter_DblClick()
On Error GoTo ErrorHandler
    
    mboTempoLengthAfter.top = txtTempoLengthAfter.top
    mboTempoLengthAfter.Left = txtTempoLengthAfter.Left
    mboTempoLengthAfter.Height = txtTempoLengthAfter.Height
    mboTempoLengthAfter.Visible = True
    mboTempoLengthAfter.text = txtTempoLengthAfter.text
    dontExit = True
    
    selectAllIfEffectWanted
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtTempoLengthAfter_DblClick: " & Err.Number)
End Sub

'Private Sub cntEffContainer_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
'On Error GoTo ErrorHandler
'
'    Static prevSelStart As Long
'    Static prevSelEnd As Long
'
'
'
'
'    Static prevSelStart As Long
'    Static prevSelEnd As Long
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "cntEffContainer_MouseMove: " & Err.Number)
'End Sub

Private Sub mboTempoLengthAfter_Validate(Cancel As Boolean)
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "mboTempoLengthAfter_Validate: " & Err.Number)
End Sub

Private Sub mboTempoLengthAfter_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler
    
    If KeyAscii = 13 Then
        performChangeTempoByInData mboTempoLengthAfter.text
        
    ElseIf KeyAscii = 27 Then
        mboTempoLengthAfter.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "mboTempoLengthAfter_KeyPress: " & Err.Number)
End Sub


Private Sub sldTempo_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    selectAllIfEffectWanted
    
    mboTempoLengthAfter.Visible = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldTempo_MouseDown: " & Err.Number)
End Sub

Private Sub sldTempo_Change()
On Error GoTo ErrorHandler
    
    Dim tempoRate As Single
    Dim oldLength As Long
    Dim newLength As Long
    
    tempoRate = ((sldTempo.value - 10000) / 100)
    
    txtEff_TempoPercentage.text = -1 * tempoRate
    asxTempoPercent.Caption = tempoRate & " %"
    
    oldLength = checkLongNumeric(txtTempoLengthNow.Tag)
    newLength = oldLength + (oldLength * tempoRate) / 100
    txtTempoLengthAfter.text = GetTimeWithMS(newLength)
    txtTempoLengthAfter.Tag = newLength
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_RemoveSilence_Click: " & Err.Number)
End Sub

Private Sub performChangeTempoByInData(inData As String)
On Error GoTo ErrorHandler
    
    Dim oldLength As Long
    Dim newLength As Long
    Dim difference As Long
    Dim diffPercent As Single
    
    Dim inDataString As String
    
    inDataString = Left$(inData, 2) & ":" & Mid$(inData, 3, 2) & ":" & Mid$(inData, 5, 2)
    
    oldLength = checkLongNumeric(txtTempoLengthNow.Tag)
    'inDataString = Left$(inData, 8)
    
    
    newLength = TimeToMS(inDataString) + checkNumeric(Right$(inData, 3))
    
      
    difference = Abs(oldLength - newLength)
    
    
    
    'oldlenght:difference = 100: diffPercent
    diffPercent = (difference * 100) / oldLength
    
    If newLength < oldLength Then
        txtEff_TempoPercentage.text = diffPercent '-1 * tempoRate
    ElseIf oldLength < newLength Then
        txtEff_TempoPercentage.text = -1 * diffPercent
    End If
    
    dontExit = False
    
    mboTempoLengthAfter.Visible = False
    cmdEffects_TempoChange_Click
     
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "performChangeTempoByInData: " & Err.Number)
End Sub


Private Sub sldTempo_Scroll()
On Error GoTo ErrorHandler

    sldTempo_Change

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldTempo_Scroll: " & Err.Number)
End Sub

Private Sub sldTempo_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    cmdEffects_TempoChange_Click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldTempo_MouseUp: " & Err.Number)
End Sub

Private Sub txtEff_TempoPercentage_Change()
On Error GoTo ErrorHandler

'    Dim tempoRate As Single
'
'    If txtEff_TempoPercentage.text = "" Then
'        Exit Sub
'    End If
'
'    LabelPerc.Caption = checkNumeric(txtEff_TempoPercentage.text) & " %"
'
'    tempoRate = txtEff_TempoPercentage.text
'    'sldTempo.value = tempoRate * 100

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtEff_TempoPercentage_Change: " & Err.Number)
End Sub

Private Sub cmdEffects_TempoChange_Click()
On Error GoTo ErrorHandler
    
    ' check if we have a selected range
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim tempoRate As Single
    
    GetSelectedRange nBeginSelectionInMs, nEndSelectionInMs
    
    tempoRate = txtEff_TempoPercentage.text
    
    displayEffectRangeStartPreserve = nBeginSelectionInMs
    displayEffectRangeEndToPreserve = nBeginSelectionInMs + checkLongNumeric(txtTempoLengthAfter.Tag) 'nEndSelectionInMs
    
    Bool_EffectProcessed = True
       
    ' tempo:
    ActiveSoundEditor1.Effects.TempoApply nBeginSelectionInMs, nEndSelectionInMs, tempoRate
    
    txtEff_TempoPercentage.text = 0
    
    sldTempo.value = 10000

    ' playback rate
    'ActiveSoundEditor1.Effects.PlaybackRateApply nBeginSelectionInMs, nEndSelectionInMs, tempoRate
    
    ' pitch:
    'ActiveSoundEditor1.Effects.PitchApply nBeginSelectionInMs, nEndSelectionInMs, tempoRate
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_TempoChange_Click: " & Err.Number)
End Sub

Private Sub Slider80Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider80Hz.value - 1500
    fGain = (ownGain / 100)
    
    'Slider80Hz.text = fGain
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 80, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider80Hz_Change: " & Err.Number)
End Sub

Private Sub Slider80Hz_Scroll()
On Error GoTo ErrorHandler

    Slider80Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider80Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider170Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider170Hz.value - 1500
    fGain = (ownGain / 100)
    
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 170, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider170Hz_Change: " & Err.Number)
End Sub

Private Sub Slider170Hz_Scroll()
On Error GoTo ErrorHandler

    Slider170Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider170Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider310Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider310Hz.value - 1500
    fGain = (ownGain / 100)
    
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 310, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider310Hz_Change: " & Err.Number)
End Sub

Private Sub Slider310Hz_Scroll()
On Error GoTo ErrorHandler

    Slider310Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider310Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider600Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider600Hz.value - 1500
    fGain = (ownGain / 100)
    
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 600, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider600Hz_Change: " & Err.Number)
End Sub

Private Sub Slider600Hz_Scroll()
On Error GoTo ErrorHandler

    Slider600Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider600Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider1000Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider1000Hz.value - 1500
    fGain = (ownGain / 100)
      
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 1000, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider1000Hz_Change: " & Err.Number)
End Sub

Private Sub Slider1000Hz_Scroll()
On Error GoTo ErrorHandler

    Slider1000Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider1000Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider3000Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider3000Hz.value - 1500
    fGain = (ownGain / 100)
     
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 3000, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider3000Hz_Change: " & Err.Number)
End Sub

Private Sub Slider3000Hz_Scroll()
On Error GoTo ErrorHandler

    Slider3000Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider3000Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider6000Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider6000Hz.value - 1500
    fGain = (ownGain / 100)
     
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 6000, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider6000Hz_Change: " & Err.Number)
End Sub

Private Sub Slider6000Hz_Scroll()
On Error GoTo ErrorHandler

    Slider6000Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider6000Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider12000Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider12000Hz.value - 1500
    fGain = (ownGain / 100)
     
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 12000, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider12000Hz_Change: " & Err.Number)
End Sub

Private Sub Slider12000Hz_Scroll()
On Error GoTo ErrorHandler

    Slider12000Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider12000Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider14000Hz_Change()
On Error GoTo ErrorHandler
    
    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider14000Hz.value - 1500
    fGain = (ownGain / 100)
     
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 14000, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider14000Hz_Change: " & Err.Number)
End Sub

Private Sub Slider14000Hz_Scroll()
On Error GoTo ErrorHandler

    Slider14000Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider14000Hz_Scroll: " & Err.Number)
End Sub

Private Sub Slider16000Hz_Change()
On Error GoTo ErrorHandler

    Dim ownGain As Single
    Dim fGain As Single
    
    ownGain = Slider16000Hz.value - 1500
    fGain = (ownGain / 100)
    
    ActiveSoundEditor1.Effects.EqualizerBandSetGain 16000, fGain
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider16000Hz_Change: " & Err.Number)
End Sub

Private Sub Slider16000Hz_Scroll()
On Error GoTo ErrorHandler

    Slider16000Hz_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Slider16000Hz_Scroll: " & Err.Number)
End Sub

Private Sub cmdEffects_Equalizer_Click()
On Error GoTo ErrorHandler

    ' check if we have a selected range
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    
    GetSelectedRange nBeginSelectionInMs, nEndSelectionInMs
    
    Bool_EffectProcessed = True
    
    displayEffectRangeStartPreserve = nBeginSelectionInMs
    displayEffectRangeEndToPreserve = nEndSelectionInMs
    
    ' apply equalizer settings
    ActiveSoundEditor1.Effects.EqualizerApply nBeginSelectionInMs, nEndSelectionInMs
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffects_Equalizer_Click: " & Err.Number)
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*** EFFECTS init
'******************************************************************************************************
'******************************************************************************************************
Private Sub ResetEqualizerBands()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim nBands As Integer
    nBands = ActiveSoundEditor1.Effects.EqualizerBandGetCount()
    For i = 0 To nBands - 1
        Dim fFrequency As Single
        fFrequency = ActiveSoundEditor1.Effects.EqualizerBandGetFrequency(i)
        ActiveSoundEditor1.Effects.EqualizerBandSetGain fFrequency, 0
    Next i

    Slider80Hz.value = 1500
    Slider170Hz.value = 1500
    Slider310Hz.value = 1500
    Slider600Hz.value = 1500
    Slider1000Hz.value = 1500
    Slider3000Hz.value = 1500
    Slider6000Hz.value = 1500
    Slider12000Hz.value = 1500
    Slider14000Hz.value = 1500
    Slider16000Hz.value = 1500
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ResetEqualizerBands: " & Err.Number)
End Sub

Private Sub UpdateBandsValues()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim fBandwidth As Single
    Dim fGain As Single
        
    Dim nBands As Integer
    nBands = ActiveSoundEditor1.Effects.EqualizerBandGetCount()
    For i = 0 To nBands - 1
        ' get settings for the specific band, we are interested in knowing the actual "gain"
        Dim fFrequency As Single
        fFrequency = ActiveSoundEditor1.Effects.EqualizerBandGetFrequency(i)
        ActiveSoundEditor1.Effects.EqualizerBandGetParams fFrequency, fBandwidth, fGain
    
        Select Case fFrequency
        Case 80
            Slider80Hz.value = 1500 + (fGain * 100)
        Case 170
            Slider170Hz.value = 1500 + (fGain * 100)
        Case 310
            Slider310Hz.value = 1500 + (fGain * 100)
        Case 600
            Slider600Hz.value = 1500 + (fGain * 100)
        Case 1000
            Slider1000Hz.value = 1500 + (fGain * 100)
        Case 3000
            Slider3000Hz.value = 1500 + (fGain * 100)
        Case 6000
            Slider6000Hz.value = 1500 + (fGain * 100)
        Case 12000
            Slider12000Hz.value = 1500 + (fGain * 100)
        Case 14000
            Slider14000Hz.value = 1500 + (fGain * 100)
        Case 16000
            ' this band is available only for sounds with a sample rate equal or higher to 48000 Hz
            Slider16000Hz.value = 1500 + (fGain * 100)
        End Select
    Next i
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "UpdateBandsValues: " & Err.Number)
End Sub

Private Sub ComboPresets_Change()
On Error GoTo ErrorHandler
    
    If ComboPresets.ListIndex = 0 Then
        ' reset equalizer values and exit
        ResetEqualizerBands
        Exit Sub
    End If
    
    ' load preset keeping in mind that the first element is 'None' so we have to decrease the value
    ActiveSoundEditor1.Effects.EqualizerLoadPresets ComboPresets.ListIndex - 1
    
    ' update the gain for each band
    UpdateBandsValues
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ComboPresets_Change: " & Err.Number)
End Sub

Private Sub ComboPresets_Click()
On Error GoTo ErrorHandler

    selScroll = ""
    ComboPresets_Change
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ComboPresets_Click: " & Err.Number)
End Sub

Private Sub initEqualizer()
On Error GoTo ErrorHandler
    
    ' fill the combo box with the available presets
    With ComboPresets
        .Clear
        .AddItem sysCaptions_common_metadata(239) '"Nincs beállítva"
        .AddItem "Classical"
        .AddItem "Club"
        .AddItem "Dance"
        .AddItem "Full Bass"
        .AddItem "Full Bass Treble"
        .AddItem "Full Treble"
        .AddItem "Laptop Speakers"
        .AddItem "Large Hall"
        .AddItem "Live"
        .AddItem "Party"
        .AddItem "Pop"
        .AddItem "Reggae"
        .AddItem "Rock"
        .AddItem "Ska"
        .AddItem "Soft"
        .AddItem "Soft Rock"
        .AddItem "Techno"
        
        .ListIndex = 0
    End With
    
    Slider6000Hz.Visible = True
    Slider12000Hz.Visible = True
    Slider14000Hz.Visible = True
    Slider16000Hz.Visible = True
    
    ' hide sliders not useful for certain sample rates
    Dim nSampleRate As Long
    nSampleRate = ActiveSoundEditor1.GetFrequency()
    If nSampleRate <= 11025 Then
        Slider6000Hz.Visible = False
        Slider12000Hz.Visible = False
        Slider14000Hz.Visible = False
        Slider16000Hz.Visible = False
    ElseIf nSampleRate <= 22050 Then
        Slider12000Hz.Visible = False
        Slider14000Hz.Visible = False
        Slider16000Hz.Visible = False
    ElseIf nSampleRate <= 44100 Then
        Slider16000Hz.Visible = False
    End If
    
    ' check if equalizer bands have already been created
    Dim nBands As Integer
    nBands = ActiveSoundEditor1.Effects.EqualizerBandGetCount()
    If nBands = 0 Then
        ' create equalizer bands inside the control
        ActiveSoundEditor1.Effects.EqualizerBandAdd 80, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 170, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 310, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 600, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 1000, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 3000, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 6000, 12, 0
        ' these band are available only for sounds with a sample rate starting from 44100 Hz
        ActiveSoundEditor1.Effects.EqualizerBandAdd 12000, 12, 0
        ActiveSoundEditor1.Effects.EqualizerBandAdd 14000, 12, 0
        ' this band is available only for sounds with a sample rate starting from 48000 Hz
        ActiveSoundEditor1.Effects.EqualizerBandAdd 16000, 12, 0
    Else
        ' update the gain for each band
        UpdateBandsValues
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initEqualizer: " & Err.Number)
End Sub

'************************************************************************************************************
'************************************************************************************************************
'*** common functions
'************************************************************************************************************
'************************************************************************************************************
Private Function checkIsEditorActionOn(callerCommand As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim isOn As Boolean
    Dim thisEditorActionIs As String
    
    Select Case editorActionIs
        Case "build waveform"
            isOn = True
        Case "display waveform"
            isOn = True
        Case "play"
            isOn = True
        Case "record"
            isOn = True
        Case "record"
            isOn = True
        Case "loading"
            isOn = True
        Case "saving"
            isOn = True
        Case "edit"
            isOn = True
        Case Else
            isOn = False
    End Select
    
    thisEditorActionIs = editorActionIs
    
    If creatingPeek = True Then
        isOn = True
        thisEditorActionIs = thisEditorActionIs & " creating Peek"
    End If
    
    If isOn = False Then
        checkIsEditorActionOn = False
    Else
        ErrorLogWrite "", "can't " & callerCommand & " during " & thisEditorActionIs
        checkIsEditorActionOn = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIsEditorActionOn: " & Err.Number)
End Function

Private Function checkIsTeaserActionOn(callerCommand As String) As Boolean
On Error GoTo ErrorHandler
   
    If creatingTeasers = True Then
        ErrorLogWrite "", "can't " & callerCommand & " during creating Teasers"
        checkIsTeaserActionOn = True
    End If
    
    If creatingUnderlay = True Then
        ErrorLogWrite "", "can't " & callerCommand & " during creating Underlay"
        checkIsTeaserActionOn = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIsTeaserActionOn: " & Err.Number)
End Function

Private Sub addLogEvent(ByVal logText As String)
On Error GoTo ErrorHandler
    
    'Call ErrorLogWrite("ERR", "receditor: " & logText)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "receditor addLogEvent :" & Err.Number & "  " & Err.Description)
End Sub

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
On Error GoTo ErrorHandler

    Dim newValue As Long
    Dim Lstep As Single

    Lstep = 1
    
    If Rotation > 0 Then
        If cmdEditZoomIn.Enabled = True Then cmdEditZoomIn_Click
    Else
        If cmdEditZoomOut.Enabled = True Then Call cmdEditZoomOut_Click
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "VoiceEditor MouseScroll: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Private Sub Form_Paint()
On Error GoTo ErrorHandler
    
'    If waveformLoaded = False Then
'        waveformLoaded = True
'        Call createWaveForm(False)
'        'addLogEvent "paint: " & Now
'    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_Paint: " & Err.Number)
End Sub

' key functions
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    'Call addLogEvent("" & KeyCode & " " & Shift)
    
    If disableScrollActions = True Then Exit Sub
    
    Call checkAndHookForm("receditor", "receditor")

    Select Case KeyCode
        Case vbKeyControl
            controlPressed = True
        Case vbKeyDelete
            Call cmdEditCut_Click
        Case vbKeyA
            If controlPressed = True Then Call btnSelectAll_Click
        Case vbKeyUp
            cmdEditZoomIn_Click
        Case vbKeyDown
            cmdEditZoomOut_Click
        Case vbKeyM
            btnInsertCuePoint_Click
        Case vbKeyX
            If controlPressed = True Then Call cmdEditCut_Click
        Case vbKeyC
            If controlPressed = True Then
                Call cmdEditCopy_Click
            ElseIf Shift = 1 Then
                'If cmdDeselect.Enabled = True Then Call cmdDeselect_Click
            End If
        Case vbKeyV
            If controlPressed = True Then Call cmdEditPasteInsert_Click
        Case vbKeyZ
            If controlPressed = True Then Call cmdEditUndo_Click
        Case vbKeyI
            If controlPressed = True Then
                'SetMarkerInPosition
            ElseIf Shift = 1 Then
                shiftAndKeyPressed_I = True
            End If
        Case vbKeyO
            If controlPressed = True Then
                'SetMarkerOutPosition
            ElseIf Shift = 1 Then
'                If shiftAndKeyPressed_I = True Then
'                    Call cmdSelectMarkedSelection_Click
'                End If
            End If
        Case vbKeyHome
            
            If controlPressed = True Then
                commandGotoStart_Click
            ElseIf Shift = 1 Then
                Call selectFromCursorToBeginning
            End If
        Case vbKeyH
            If controlPressed = True Then commandGotoStart_Click
        Case vbKeyEnd
            If controlPressed = True Then
                commandGoToEnd_Click
            ElseIf Shift = 1 Then
                Call selectFromCursorToEnd
            End If
        Case vbKeyE
            If controlPressed = True Then commandGoToEnd_Click
        Case vbKeyS
            If controlPressed = True Then
                txtVoiceTitle.Locked = True
                txtVoiceTitle.backColor = &H8000000F
                Call btnSaveThisName_Click
            End If
        Case vbKeyLeft
            If controlPressed = True Then Call moveSelectionLeft
        Case vbKeyRight
            If controlPressed = True Then Call moveSelectionRight
        Case vbKeyR
            If controlPressed = True Then Call CommandStartRec_Click
'        Case vbKeyI
'            Call cmdImport_Click
        Case vbKeySpace
            If ActiveSoundEditor1.GetSoundDuration > 0 Then
                If controlPressed = False Then
                    If editorActionIs = "stop" Or editorActionIs = "" Then
                        Call CommandPlaySelection_Click
                    ElseIf editorActionIs = "play" Then
                        Call CommandStop_Click
                    End If
                Else
                    CommandPlay_Click
                End If
            End If
        Case vbKeyEscape
            If dontExit = False Then Call cmdOK_Click
    End Select
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_KeyDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    If Shift = 0 Then
        shiftAndKeyPressed_I = False
    End If
    
    Select Case KeyCode
        Case vbKeyControl
            controlPressed = False
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_KeyUp: " & Err.Number & "  " & Err.Description)
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler
   
    'Debug.Print "editorActionIs: " & editorActionIs
    
    If disableScrollActions = True Then Exit Sub
    
    Select Case KeyAscii
        ' space
        Case 32
            ' do not play/stop when title edited
            If txtVoiceTitle.Locked = False Then
                'Debug.Print "yes"
                Exit Sub
            End If
             
            If controlPressed = True Then
                Call CommandPlay_Click
            Else
                Select Case editorActionIs
                    Case "play"
                        CommandStop_Click
                    Case "record"
                        CommandStop_Click
                    Case "stop"
                        CommandPlaySelection_Click
                    Case "edit done"
                        CommandPlaySelection_Click
                    Case "loading done"
                        CommandPlaySelection_Click
                    Case "playback done"
                        CommandPlaySelection_Click
                    Case "saving done"
                        CommandPlaySelection_Click
                    Case ""
                        CommandPlaySelection_Click
                    Case Else
                        CommandStop_Click
                End Select
            End If
        
        Case 13
            CommandPause_Click
    End Select
    
    'Debug.Print "KeyAscii: " & KeyAscii
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_KeyPress: " & Err.Number & "  " & Err.Description)
End Sub


'************************************************************************************************************
'************************************************************************************************************
'*** startup functions
'************************************************************************************************************
'************************************************************************************************************
Private Sub setCaptionsRecEditor()
On Error GoTo ErrorHandler
    
    lblKijelolesEleje.Caption = Replace$(sysCaptions_receditor_expression(10), ":", "") & ":"
    lblKijelolesVege.Caption = Replace$(sysCaptions_receditor_expression(11), ":", "") & ":"
    lblKijelolesHossza.Caption = Replace$(sysCaptions_receditor_expression(12), ":", "") & ":"
    lblTeljesHossz.Caption = Replace$(sysCaptions_receditor_expression(13), ":", "") & ":"
        
    cmdCloseCancel.Caption = sysCaptions_common_expression(17) ' "MÉGSEM"
    
    lblVoiceTitle.Caption = sysCaptions_receditor_expression(1) '"Hanganyag címe"
    lblVoiceCategory.Caption = sysCaptions_receditor_expression(2) ' "(Kategória: minden voice)"
    
    btnRecordMode(0).Caption = sysCaptions_receditor_expression(16) ' "felvétel folytatása"
    btnRecordMode(1).Caption = sysCaptions_receditor_expression(15) ' "új felvétel"
    
    btnEffectMode(0).Caption = sysCaptions_receditor_expression(17) ' "Effektek"
    btnEffectMode(1).Caption = sysCaptions_receditor_expression(18) ' "Markerek"
    
    
    btnEffect(0).Caption = sysCaptions_receditor_expression(20) ' "Hangerõ"
    btnEffect(1).Caption = sysCaptions_receditor_expression(21) ' "Szünet"
    btnEffect(2).Caption = sysCaptions_receditor_expression(22) ' "Hangszín"
    btnEffect(3).Caption = sysCaptions_receditor_expression(23) ' "Tempó"
    'Me.btnEffects
    
    
    cmdEffects_Normalize.Caption = sysCaptions_receditor_expression(24) ' "Normalizál"
    
    'lblVolume
    'lblNormalize
    
    lblTempo_Adjust.Caption = sysCaptions_receditor_expression(25)  '"Tempó változtatása"
    lblTempo_CurrentLength.Caption = sysCaptions_receditor_expression(26) & ":" '"Jelenlegi hossz"
    lblTempo_NeededLength.Caption = sysCaptions_receditor_expression(27) & ":"  '"Szükséges hossz"
    
    
    lblSilence.Caption = sysCaptions_receditor_expression(28) ' "Szünet beszúrása"
    lblSilence_Trim.Caption = sysCaptions_receditor_expression(29) ' "Szünet törlése"
    lblSilence_Volume.Caption = sysCaptions_receditor_expression(30) ' "hangerõ"
    lblSilence_MinLength.Caption = sysCaptions_receditor_expression(31) '"min. hossz"
    
    lblEqPresets.Caption = sysCaptions_receditor_expression(32)
    
    cmdEffects_Equalizer.Caption = "OK"
    cmdEffects_InsertSilence.Caption = "OK"
     
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsRecEditor: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub getRecEditorRadiosTo2Buttons()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisRadio As String
    Dim radioNr As Integer
    
    If (Not radioArray) = True Then Exit Sub
    
    For i = LBound(radioArray) To UBound(radioArray)
        thisRadio = getAvailableElementString(radioArray, i)
        If Len(thisRadio) > 0 Then
            btnSaveToRadio(radioNr).Caption = thisRadio
            btnSaveToRadio(radioNr).Tag = i
            btnSaveToRadio(radioNr).Enabled = True
            If radioNr = 3 Then Exit Sub ' show first 4 stations
            radioNr = radioNr + 1
        End If
    Next i

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "getRecEditorRadiosTo2Buttons: " & Err.Number)
End Sub


Private Sub sldInputLevel_Scroll()
On Error GoTo ErrorHandler
    
    defRecorderInputVolume = sldInputLevel.value
    ActiveSoundRecorder1.SetInputDeviceChannelVolume defRecorderSndCrd, defRecorderInput, defRecorderInputVolume
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sldInputLevel_Scroll: " & Err.Number)
End Sub

Private Sub resizeControls()
On Error GoTo ErrorHandler
    
    Dim recEditorWidth As Single
    Dim recEditorHeight As Single
    Dim questionTop As Single
    
    recEditorWidth = Me.Width / Screen.TwipsPerPixelX
    recEditorHeight = Me.Height / Screen.TwipsPerPixelY
    
    If recEditorWidth < 700 Then Exit Sub
    If recEditorHeight < 200 Then Exit Sub
    
    cntTopControls.Width = recEditorWidth
    cntMainButtons.Left = 0 ' for develope
    
    'cntMainButtons.Width = cntLeftHolder.Width
    
    
    cntTopControls.top = 0
    'frm42SoundBrowser.Caption = cntTopControls.Height
    
    cntMainButtons.top = cntTopControls.top + cntTopControls.Height
    
    
    cntLeftHolder.top = cntMainButtons.top + cntMainButtons.Height
    cntPeekHolder.top = cntLeftHolder.top
    
    'Exit Sub
    
    cntRightHolder(0).top = cntLeftHolder.top
    cntRightHolder(1).top = cntLeftHolder.top
    cntRightHolder(2).top = cntLeftHolder.top
    
    ' main frames
    Dim rightHolderWidth As Single
    
    rightHolderWidth = (recEditorWidth * 0.226) + 16
    cntRightHolder(0).Width = rightHolderWidth + 10 ' - 50 '/ Screen.TwipsPerPixelX)
    cntRightHolder(1).Width = rightHolderWidth
    cntRightHolder(2).Width = rightHolderWidth
    
    txtLogEvents.Width = rightHolderWidth
    
    cntLeftHolder.Width = recEditorWidth - (cntPeekHolder.Width + rightHolderWidth)
    
    cntPeekHolder.Left = cntLeftHolder.Left + cntLeftHolder.Width
    cntRightHolder(0).Left = cntPeekHolder.Left + cntPeekHolder.Width
    cntRightHolder(1).Left = cntRightHolder(0).Left
    cntRightHolder(2).Left = cntRightHolder(0).Left
        
    txtVoiceTitle.Width = imgTopTitle.Width - 14
    
    
    cntLeftHolder.Height = recEditorHeight - (cntTopControls.Height + cntMainButtons.Height + 20)
    cntPeekHolder.Height = cntLeftHolder.Height
    Call scalePicture(cntLeftHolder)
    Call scalePicture(cntPeekHolder)
    
    ' effects
    cntRightHolder(0).Height = cntPeekHolder.Height
    cntRightHolder(1).Height = cntPeekHolder.Height
    cntRightHolder(2).Height = cntPeekHolder.Height
    Call scalePicture(cntRightHolder(0))
    
    cntEffContainer(0).Width = rightHolderWidth - 30
    cntEffContainer(1).Width = cntEffContainer(0).Width
    cntEffContainer(2).Width = cntEffContainer(0).Width
    cntEffContainer(3).Width = cntEffContainer(0).Width
    
   
    btnEffect(0).Width = (cntRightHolder(0).Width / 4) - 16
    btnEffect(1).Width = btnEffect(0).Width
    btnEffect(2).Width = btnEffect(0).Width
    btnEffect(3).Width = btnEffect(0).Width
     
    
    btnEffect(1).Left = btnEffect(0).Left + btnEffect(0).Width + 4
    btnEffect(2).Left = btnEffect(1).Left + btnEffect(1).Width + 4
    btnEffect(3).Left = btnEffect(2).Left + btnEffect(2).Width + 4
    
    
    btnEffect(0).Height = 46
    btnEffect(1).Height = btnEffect(0).Height
    btnEffect(2).Height = btnEffect(0).Height
    btnEffect(3).Height = btnEffect(0).Height
    
    
    If (cntRightHolder(0).Height - (btnEffect(0).top + btnEffect(0).Height + 30)) > 0 Then cntEffContainer(0).Height = cntRightHolder(0).Height - (btnEffect(0).top + btnEffect(0).Height + 30)
    cntEffContainer(1).Height = cntEffContainer(0).Height
    cntEffContainer(2).Height = cntEffContainer(0).Height
    cntEffContainer(3).Height = cntEffContainer(0).Height
    
    cntEffContainer(0).top = btnEffect(0).top + btnEffect(0).Height
    cntEffContainer(1).top = cntEffContainer(0).top
    cntEffContainer(2).top = cntEffContainer(0).top
    cntEffContainer(3).top = cntEffContainer(0).top
    
    ' eff0
    If (cntEffContainer(0).Height - sldVolume_Left.top) > 0 Then sldVolume_Left.Height = cntEffContainer(0).Height - sldVolume_Left.top
    sldVolume_Right.Height = sldVolume_Left.Height
    
    lblVolume.top = sldVolume_Left.top + sldVolume_Left.Height + 4
    
    sldNormalize1.top = sldVolume_Left.top
    sldNormalize2.top = sldVolume_Left.top
    sldNormalize3.top = sldVolume_Left.top
    
    sldNormalize1.Height = sldVolume_Left.Height
    sldNormalize2.Height = sldVolume_Left.Height
    sldNormalize3.Height = sldVolume_Left.Height
    
    LevelMeter3.top = sldVolume_Left.top
    LevelMeter3.Left = sldVolume_Left.Left + sldVolume_Left.Width + 2
    LevelMeter3.Height = sldVolume_Left.Height
    
    LevelMeter4.top = sldVolume_Right.top
    LevelMeter4.Left = sldVolume_Right.Left - (sldVolume_Right.Width + 2)
    LevelMeter4.Height = sldVolume_Right.Height
    
    
    lblNormalize.top = lblVolume.top
    
    ' eff2
    
    If (cntEffContainer(0).Height - (Slider80Hz.top + 30)) > 0 Then Slider80Hz.Height = cntEffContainer(0).Height - (Slider80Hz.top + 30)
    Slider170Hz.Height = Slider80Hz.Height
    Slider310Hz.Height = Slider80Hz.Height
    Slider600Hz.Height = Slider80Hz.Height
    Slider1000Hz.Height = Slider80Hz.Height
    Slider3000Hz.Height = Slider80Hz.Height
    Slider6000Hz.Height = Slider80Hz.Height
    Slider12000Hz.Height = Slider80Hz.Height
    Slider14000Hz.Height = Slider80Hz.Height
    Slider16000Hz.Height = Slider80Hz.Height
    
    ComboPresets.top = Slider80Hz.top + Slider80Hz.Height + 2
    
    lblEqPresets.top = cmdEffects_Equalizer.top + 2
    cmdEffects_Equalizer.top = ComboPresets.top
     
    'cmdEffects_Normalize.top = sldNormalize1.top + sldNormalize1.Height - (cmdEffects_Normalize.Height + 4)
    
    ' eff 3
    If (cntEffContainer(0).Height - sldTempo.top - 10) > 0 Then sldTempo.Height = cntEffContainer(0).Height - sldTempo.top - 10
    
        
    flxCuePoints.Width = cntRightHolder(0).Width - 20
    flxCuePoints.Height = cntRightHolder(0).Height - 70
    btnCuePoint_ClearSelected.top = flxCuePoints.top + flxCuePoints.Height + 10
    btnCuePoint_ClearAll.top = btnCuePoint_ClearSelected.top
    btnCuePoint_ZoomTo.top = btnCuePoint_ClearSelected.top
    btnCuePoint_SelectThisAndNext.top = btnCuePoint_ClearSelected.top
    
    resizeCuePointsGrid
    
    ' peek holder
    LevelMeter1.Height = cntPeekHolder.Height - 22
    LevelMeter2.Height = LevelMeter1.Height
    
    sldInputLevel.top = 7
    sldInputLevel.Left = 32
    
    sldInputLevel.Height = LevelMeter1.Height
    
    
    Me.cntMainButtonsPart1.Visible = True
    Me.cntMainButtonsPart2.Visible = True
    
    Call scalePicture(cntMainButtonsPartTime)
    Call scalePicture(cntMainButtonsPart1)
    Call scalePicture(cntMainButtonsPart2)
    
    'Debug.Print cntLeftHolder.Width
    'Debug.Print lblPosition.Left
    
    
    ' hide some elements if necessary
    If cntLeftHolder.Width > 1248 Then
        'Debug.Print "case1"
        lblKijelolesEleje.Visible = True
        lblKijelolesVege.Visible = True
        
        lblKijelolesHossza.Visible = True
        lblTeljesHossz.Visible = True
        
        cntMainButtonsPartTime.Width = 281
        cntMainButtonsPart1.Left = 872
        cntMainButtonsPart2.Left = 1144
        
        cntMainButtonsPart1.Width = 161
        cntMainButtonsPart2.Width = 161
        
        lblPosition.Left = 24
        lblPosition.top = 8
        lblPosition.FontSize = 32
        
    ElseIf cntLeftHolder.Width > 1137 Then
        'Debug.Print "case2"
        lblKijelolesEleje.Visible = True
        lblKijelolesVege.Visible = True
        
        lblKijelolesHossza.Visible = False
        lblTeljesHossz.Visible = False

        cntMainButtonsPartTime.Width = 281
        cntMainButtonsPart1.Left = 872
        cntMainButtonsPart2.Left = 1030
        
        cntMainButtonsPart1.Width = 161
        cntMainButtonsPart2.Width = 161
        
        lblPosition.Left = 24
        lblPosition.top = 8
        lblPosition.FontSize = 32
     
    ElseIf cntLeftHolder.Width > 1010 Then
        'Debug.Print "case3"
        lblKijelolesEleje.Visible = False
        lblKijelolesVege.Visible = False
        
        lblKijelolesHossza.Visible = False
        lblTeljesHossz.Visible = False
        
        cntMainButtonsPartTime.Width = 260
        cntMainButtonsPart1.Left = 764
        cntMainButtonsPart2.Left = 914
        
        cntMainButtonsPart1.Visible = True
        cntMainButtonsPart2.Visible = True
        
        cntMainButtonsPart1.Width = 154
        cntMainButtonsPart2.Width = 154
        
        lblPosition.Left = 14
        lblPosition.top = 8
        lblPosition.FontSize = 30
        
    ElseIf cntLeftHolder.Width > 890 Then
        'Debug.Print "case4"
        lblKijelolesEleje.Visible = False
        lblKijelolesVege.Visible = False
        
        lblKijelolesHossza.Visible = False
        lblTeljesHossz.Visible = False
        
        cntMainButtonsPartTime.Width = 180
        cntMainButtonsPart1.Left = 670
        cntMainButtonsPart2.Left = 804
        
        cntMainButtonsPart1.Visible = True
        cntMainButtonsPart2.Visible = True
        
        lblPosition.Left = 14
        lblPosition.top = 12
        lblPosition.FontSize = 28
        
        cntMainButtonsPart1.Width = 141
        cntMainButtonsPart2.Width = 141
    Else
        'Debug.Print "case5"
        lblKijelolesEleje.Visible = False
        lblKijelolesVege.Visible = False
        
        lblKijelolesHossza.Visible = False
        lblTeljesHossz.Visible = False
        
        cntMainButtonsPartTime.Width = 180
        cntMainButtonsPart1.Left = 670
        cntMainButtonsPart2.Left = 804
        
        'cntMainButtonsPartTime.Width = 281
        cntMainButtonsPart1.Visible = True
        cntMainButtonsPart2.Visible = False
        
        lblPosition.top = 12
        lblPosition.FontSize = 28
        
       cntMainButtonsPart1.Width = 141
        'cntMainButtonsPart2.Width = 151
    End If
    
    Call scalePicture(cntMainButtonsPartTime)
    Call scalePicture(cntMainButtonsPart1)
    Call scalePicture(cntMainButtonsPart2)
    
    cntMiddleEffectMode.Left = cntRightHolder(0).Left ' + cntRightHolder(0).Width - 210
    
    
    cntTopButtons.Width = recEditorWidth
    
'    If cntRightHolder(0).Width > 378 Then
'        btnRecordMode(0).Width = 84
'        btnRecordMode(1).Width = 84
'
'        btnEffectMode(0).Width = 84
'        btnEffectMode(0).Width = 84
'
'        btnRecordMode(0).Left = 0
'        btnRecordMode(1).Left = 96
'
'        btnEffectMode(0).Left = 191
'        btnEffectMode(1).Left = 280
'    Else
        btnRecordMode(0).Width = (cntRightHolder(0).Width / 4) - 10
        btnRecordMode(1).Width = btnRecordMode(0).Width
        
        btnEffectMode(0).Width = btnRecordMode(0).Width
        btnEffectMode(1).Width = btnRecordMode(0).Width
        
        btnRecordMode(0).Left = 0
        btnRecordMode(1).Left = btnRecordMode(0).Left + btnRecordMode(0).Width + 5
        
        btnEffectMode(0).Left = btnRecordMode(1).Left + btnRecordMode(1).Width + 5
        btnEffectMode(1).Left = btnEffectMode(0).Left + btnEffectMode(0).Width + 5
    'End If
    'Debug.Print cntRightHolder(0).Width

    'Call scalePicture(cntMiddleRecordMode)
    
    ' main surfaces
    If cntLeftHolder.Height > 525 Then
        Picture1.Height = cntLeftHolder.Height - (50)
    Else
        Picture1.Height = cntLeftHolder.Height - (40)
    End If
    Picture2.Height = Picture1.Height
    
    
    Picture1.Width = cntLeftHolder.Width - 40
    Picture2.Width = Picture1.Width
    
    pctEditorActivity.top = (Picture1.Height / 2) - pctEditorActivity.Height + 10
    pctEditorActivity.Left = (Picture1.Width / 2) - (pctEditorActivity.Width / 2)
    
    With pctQuestion
        questionTop = (cntLeftHolder.top + 40) + ((Picture1.Height / 2) - .Height + 16)
        If questionTop > 0 Then .top = questionTop
        .Left = (Picture1.Width / 2) - (.Width / 2)
        '.Visible = True
    End With
    
    'Debug.Print "pctQuestion.top: " & pctQuestion.top
    'Debug.Print "pctQuestion.Left: " & pctQuestion.Left
    
    If editorActionIs <> "isrecording" Then
        ActiveSoundEditor1.WaveformAnalyzer.Move Picture1.Left, Picture1.top, Picture1.Width, Picture1.Height
    End If
    
    If pctQuestion.Visible = True Then pctQuestion.ZOrder 0
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "receditor resizeControls: " & Err.Description & " " & Erl)
End Sub

Private Sub resizeAtStart()
On Error GoTo ErrorHandler

    cmdNew.top = 13
    cmdImport.top = 13
    cmdEditCut.top = 13
    cmdEditCopy.top = 13
    cmdEditPasteInsert.top = 13
    cmdEditUndo.top = 13
    btnSaveThisName.top = 13
    btnExportSound.top = 13
    btnSaveSelectionToNew.top = 13
    cmdEditZoomIn.top = 13
    cmdEditZoomOut.top = 13
    cmdOK.top = 13
    
    btnZoomTo.top = 13
    btnClear.top = 13
    btnClearAll.top = 13
    cmdEditZoomToSelection.top = 13
    cmdEditZoomToAll.top = 13
    btnSelectAll.top = 13
    
    
    commandPlaySelection.top = 9
    CommandStop.top = 9
    CommandPause.top = 9
    CommandStartRec.top = 9
    btnRewind.top = 9
    btnForward.top = 9
    CommandPlay.top = 9
    commandGotoStart.top = 9
    commandGoToEnd.top = 9
    btnInsertCuePoint.top = 9
    
    
    
    ' peek holder
    LevelMeter1.top = 7
    LevelMeter2.top = LevelMeter1.top
    
    LevelMeter1.Left = 5
    LevelMeter2.Left = 18
    
    ' main surfaces
    Picture1.Left = 30
    Picture2.Left = Picture1.Left
    Picture1.top = 10
    Picture2.top = Picture1.top
    
    cntEffContainer(0).backColor = niceBorderColor
    cntEffContainer(1).backColor = niceBorderColor
    cntEffContainer(2).backColor = niceBorderColor
    cntEffContainer(3).backColor = niceBorderColor
    
    
    cntEffContainer(0).Left = 5
    cntEffContainer(1).Left = 5
    cntEffContainer(2).Left = 5
    cntEffContainer(3).Left = 5
    
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "resizeAtStart: " & Err.Description)
End Sub

Public Sub activateRecordModeButton(Index As Integer, toActivate As Integer)
On Error GoTo ErrorHandler
    
    
    Select Case Index
        Case 0
            Set btnRecordMode(Index).Picture = imlRecordMode.ListImages(1 + toActivate).Picture
        Case 1
            Set btnRecordMode(Index).Picture = imlRecordMode.ListImages(1 + toActivate).Picture
    End Select

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "activateRecordModeButton: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Public Sub activateEffectButton(Index As Integer, toActivate As Integer)
On Error GoTo ErrorHandler
   
   Select Case Index
        Case 0
            Set btnEffect(Index).Picture = imlEffect.ListImages(1 + toActivate).Picture
        Case 1
            Set btnEffect(Index).Picture = imlEffect.ListImages(1 + toActivate).Picture
        Case 2
            Set btnEffect(Index).Picture = imlEffect.ListImages(1 + toActivate).Picture
        Case 3
            Set btnEffect(Index).Picture = imlEffect.ListImages(1 + toActivate).Picture
    End Select

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "activateEffectButton: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Public Sub activateEffectModeButton(Index As Integer, toActivate As Integer)
On Error GoTo ErrorHandler
   
    Select Case Index
        Case 0
            Set btnEffectMode(Index).Picture = imlRecordMode.ListImages(1 + toActivate).Picture
        Case 1
            Set btnEffectMode(Index).Picture = imlRecordMode.ListImages(1 + toActivate).Picture
    End Select

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "activateEffectModeButton: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Private Sub Form_Resize()
On Error GoTo ErrorHandler
    
    resizeControls
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "receditor resize: " & Err.Description)
End Sub

Private Sub createWaveForm()
On Error GoTo ErrorHandler
    
'    If toDestroy = True Then
'        ActiveSoundEditor1.WaveformAnalyzer.Destroy
'        ActiveSoundEditor1.WaveformAnalyzer.FreeMemory
'    End If
    
    ' create the waveform analyzer (always call this function on the end of the form's Load routine)
    ActiveSoundEditor1.WaveformAnalyzer.Create cntLeftHolder.hWnd, Picture1.ScaleLeft, Picture1.ScaleTop, Picture1.ScaleWidth, Picture1.ScaleHeight
    ActiveSoundEditor1.WaveformAnalyzer.EnableScrollbarsDuringPlayback BOOL_TRUE
    ActiveSoundEditor1.EnableSoundPreloadForPlayback (BOOL_TRUE)
    
    
    ' get the actual analyzer settings
    Dim settings As WAVEFORM_ANALYZER_SETTINGS_2
    '***********************************************************************
    '*** settings 1
    '***********************************************************************
    ActiveSoundEditor1.WaveformAnalyzer.GetGraphicalSettings2 VarPtr(settings)

    ' hide the bottom scrollbar
    settings.bScrollbarVisibleBottom = False
    settings.colorRulersBackground = &H808080 '
    settings.colorRulersLines = &H8000000F '&H808080
    settings.colorRulersText = vbWhite '&H8000000F '&H808080
    
    'settings.nWavePositionLineType = LINE_MODE_SOLID
    settings.nWavePositionLineType = LINE_MODE_DASHED
    settings.nStereoVisualizationMode = STEREO_MODE_CHANNELS_MIXED 'STEREO_MODE_CHANNELS_BOTH '   =
    settings.colorWaveLine = &H80FF& 'settings.colorWaveLine = &HFFFF00
    settings.bRulerTimeVisibleTop = False
    settings.bUseHalfColorsForPeaks = False
    settings.nScaleType = SCALE_LOG
    
    settings.bAppearance3d = False
    settings.colorRulersBackground = 4208435
    settings.colorScrollbarsThumb = &HFFFF00
    
    ' apply the new settings
    ActiveSoundEditor1.WaveformAnalyzer.SetGraphicalSettings2 VarPtr(settings)
    
    
    ' create the embedded Waveform with some color different from default
    ActiveSoundRecorder1.Waveform.Create Picture1.hWnd
    ActiveSoundRecorder1.Waveform.Show BOOL_FALSE
    ActiveSoundRecorder1.Waveform.colorBackground = vbBlack

    If defRecordDisplayColor = 0 Then
        ActiveSoundRecorder1.Waveform.ColorLine = &HFFFF00
    Else
        ActiveSoundRecorder1.Waveform.ColorLine = &H80FF&
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "createWaveForm: " & Err.Description & " " & Erl)
End Sub

Private Sub showWaveform(whichWaveform As String)
On Error GoTo ErrorHandler
    
    'addLogEvent "show: " & whichWaveform
    
    If whichWaveform = "editor" Then
        Picture1.Visible = False
        ActiveSoundRecorder1.Waveform.Show BOOL_FALSE
        ActiveSoundEditor1.WaveformAnalyzer.Show BOOL_FALSE
    
    ElseIf whichWaveform = "recorder" Then
        ActiveSoundEditor1.WaveformAnalyzer.Show BOOL_FALSE
        ActiveSoundEditor1.WaveformAnalyzer.FreeMemory   ' added 20110128
        
        Picture1.Visible = True
        Picture1.ZOrder 0
        
        DoEvents
        
        ' create the embedded Waveform with some color different from default
        ActiveSoundRecorder1.Waveform.Create Picture1.hWnd
        ActiveSoundRecorder1.Waveform.Show BOOL_TRUE
    End If
    
    DoEvents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "showWaveform: " & Err.Description & " " & Erl)
End Sub

Private Sub initSoundcards()
On Error GoTo ErrorHandler
    
    'Dim result As Integer
    ActiveSoundEditor1.InitEditor Me.hWnd
    
    'MsgBox getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
    
    
    ActiveSoundRecorder1.InitRecorder Me.hWnd, defRecorderSndCrd, defRecorderInput
    ActiveSoundRecorder1.SetInputDeviceChannelDefault defRecorderSndCrd, defRecorderInput

    ActiveSoundRecorder2.InitRecorder Me.hWnd, defRecorderSndCrd, defRecorderInput
    ActiveSoundRecorder2.SetInputDeviceChannelDefault defRecorderSndCrd, defRecorderInput
    ActiveSoundRecorder2.EncodeFormats.ForRecording = ENCODING_FORMAT_MP3
    ActiveSoundRecorder2.EncodeFormats.MP3.EncodeMode = MP3_ENCODE_PRESETS
    ActiveSoundRecorder2.EncodeFormats.MP3.preset = MP3_PRESET_INSANE
    
    'MsgBox defRecorderInputVolume
    
    ActiveSoundRecorder1.SetInputDeviceChannelVolume defRecorderSndCrd, defRecorderInput, defRecorderInputVolume
    sldInputLevel.value = defRecorderInputVolume
    
    'Debug.Print "initSoundcards: " & ActiveSoundRecorder1.GetInputDeviceChannelVolume(defRecorderSndCrd, defRecorderInput)
    
    
    Amp3dj1.InitDJSystem 1, Me.hWnd, 0, 0, 0, 0
    Amp3dj1.SetAutomaticBPM BOOL_FALSE
    Amp3dj1.VUMeter.Create 0, pctDjVu.hWnd
  
    If defRecordEncodeMode = 1 Then
        'optEncodeMode(1).value = True
        ActiveSoundRecorder1.EncodeFormats.ForRecording = ENCODING_FORMAT_WAV
        ActiveSoundRecorder1.EncodeFormats.ForExporting = ENCODING_FORMAT_WAV
    Else
        'optEncodeMode(0).value = True
        ActiveSoundRecorder1.EncodeFormats.ForRecording = ENCODING_FORMAT_MP3
        ActiveSoundRecorder1.EncodeFormats.ForExporting = ENCODING_FORMAT_MP3
        ActiveSoundRecorder1.EncodeFormats.MP3.EncodeMode = MP3_ENCODE_PRESETS
        ActiveSoundRecorder1.EncodeFormats.MP3.preset = MP3_PRESET_INSANE
    End If
    
    ' create the Vu Meter bands for the recorder
    ActiveSoundRecorder1.VUMeter.Create 0

    ' enable undo operation
    ActiveSoundEditor1.UndoEnable BOOL_TRUE


'    'Call BASS_Free
    Call BASS_RecordFree
    If (BASS_RecordInit(defRecorderSndCrd) = 0) Then
        Call ErrorLogWrite("", "Can' initialize record soundcard")
    Else
        Call BASS_RecordSetDevice(defRecorderSndCrd)
    End If
    
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "receditor initSoundcards: " & Err.Description)
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    If receditorAppLoaded = True Then Exit Sub
    receditorAppLoaded = True
    
    readINIRecorder
    setLanguageRecEditor defLanguage
    setCaptionsRecEditor
    
    Me.ScaleMode = 3
    
    
    Set TimerPlaybackPos = New ccrpTimer

    With TimerPlaybackPos
      .EventType = TimerPeriodic
      .Interval = 10
      .Stats.Frequency = 20
      .Enabled = False
      'Set .Notify = Me
    End With
    
    getRecEditorRadiosTo2Buttons
    
    resizeAtStart
    
    initSoundcards
    createWaveForm
    
    If defRecordAppendMode = 0 Then
        optRecMode(0).value = True
        btnRecordMode_Click (1)
    Else
        optRecMode(1).value = True
        btnRecordMode_Click (0)
    End If
    
    btnEffect_Click (0)
    btnEffectMode_Click (0)
    
    
    volumeIsLocked = True
    Set imgToLock.Picture = Me.imlToLock.ListImages(2).Picture
    
    
    
    btnEffectMode_Click 0
    listCuePoints
    txtEff_TempoPercentage.text = 0
    
    sldNormalize1.value = 98
    'asxPanel1.Tag = 98
    'asxPanel1.Caption = SetVolumeBackString100Base(asxPanel1.Tag)
    
    'asxPanel2.Tag = 85
    'asxPanel2.Caption = SetVolumeBackString100Base(asxPanel2.Tag)
    sldNormalize2.value = 85
    
    asxPanel3.Tag = 99
    asxPanel3.Caption = SetVolumeBackString100Base(asxPanel3.Tag)
    sldNormalize3.value = 99
    
    
    ' scroll néha eltûnik
    '
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "recorder Load: " & Err.Number)
End Sub




    'ActiveSoundEditor1.SetRewindOnEndOfPlayback
    'ActiveSoundEditor1.SeekSound
    'ActiveSoundEditor1.WaveformAnalyzer.SetTrackerCursors(TRACKER_CURSOR_MODE_ARROWS,
    
    'ActiveSoundEditor1.WaveformAnalyzer.VerticalLineAdd 0, 1000, 2332223, LINE_MODE_SOLID, 1
    


Private Sub setViewPosition(ByVal viewStart As Long, ByVal viewEnd As Long, ByVal viewLength As Long)
On Error GoTo ErrorHandler
    
    'lblView(0).Caption = GetShortTimeWithMS(viewStart)
    'lblView(1).Caption = GetShortTimeWithMS(viewEnd)
    'lblView(2).Caption = GetShortTimeWithMS(viewLength)
    'DoEvents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setViewPosition: " & Err.Description & " pos: " & viewStart & " " & viewEnd & " " & viewLength)
End Sub

Private Sub setSelectionPosition(ByVal selectionStart As Long, ByVal selectionEnd As Long, ByVal selectionLength As Long)
On Error GoTo ErrorHandler
    
    lblSelection(0).Caption = GetShortTimeWithMS(selectionStart)
    lblSelection(1).Caption = GetShortTimeWithMS(selectionEnd)
    lblSelection(2).Caption = GetShortTimeWithMS(selectionLength)
    'DoEvents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSelectionPosition: " & Err.Description & " pos: " & selectionStart & " " & selectionEnd & " " & selectionLength)
End Sub


Private Sub setMainCursorPosition(ByVal pos As Long)
On Error GoTo ErrorHandler
    
    lblPosition.Tag = pos
    lblPosition.Caption = GetShortTimeWithMS(pos)
    'DoEvents
    'ActiveSoundRecorder1.GetFormattedTime(nDuration, BOOL_TRUE, BOOL_TRUE)
    'lblPosition.Caption = ActiveSoundEditor1.GetFormattedTime(nDurationInMs, BOOL_TRUE, BOOL_TRUE)
    'lblPosition.Refresh
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMainCursorPosition: " & Err.Description & " pos: " & pos)
End Sub

'****************************************************************************************************
'****************************************************************************************************
'**** MARKERS
'****************************************************************************************************
'****************************************************************************************************

Private Sub ActiveSoundEditor1_WaveAnalyzerLineMoveBegin(ByVal nUniqueId As Integer, ByVal nPosInMs As Long)
On Error GoTo ErrorHandler

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerLineMoveBegin: " & Err.Description)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalyzerLineMoveEnd(ByVal nUniqueId As Integer, ByVal nPosInMs As Long)
On Error GoTo ErrorHandler
    
    'Debug.Print nUniqueId & " " & nPosInMs
    cuePointPositionArray(nUniqueId - 1) = nPosInMs
    listCuePoints
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerLineMoveEnd: " & Err.Description)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalyzerLineMoving(ByVal nUniqueId As Integer, ByVal nPosInMs As Long, ByVal bMovedByCode As ACTIVESOUNDEDITORLib.enumBoolean)
On Error GoTo ErrorHandler

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerLineMoving: " & Err.Description)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalyzerLineReached(ByVal nUniqueId As Integer, ByVal nPosInMs As Long)
On Error GoTo ErrorHandler

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerLineReached: " & Err.Description)
End Sub


Private Sub btnInsertCuePoint_Click()
On Error GoTo ErrorHandler
    
    Dim newPosition As Long
    
    newPosition = checkLongNumeric(lblPosition.Tag)
    addCuePointToArray newPosition
    
    'If cntRightHolder(1).Visible = False Then btnEff_Click (1)
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "btnInsertVerticalLine_Click: " & Err.Description)
End Sub

Private Sub btnCuePoint_ClearSelected_Click()
On Error GoTo ErrorHandler
    
    Dim thisIndex As Integer
    Dim thisPosition As Long
    
    If checkIsHardActionOn = False Then Exit Sub
    
    If (Not cuePointPositionArray) = True Then Exit Sub
    
    With flxCuePoints
        If .RowSel = 0 Then Exit Sub
        
        thisPosition = checkLongNumeric(.TextMatrix(.RowSel, 2))
        If thisPosition > 0 Then
            thisIndex = checkNumeric(.TextMatrix(.RowSel, 1))
            cuePointPositionArray(thisIndex) = 0
            ActiveSoundEditor1.WaveformAnalyzer.VerticalLineShow thisIndex + 1, BOOL_FALSE
            ActiveSoundEditor1.WaveformAnalyzer.VerticalLineRemove thisIndex + 1
            
            btnCuePoint_ClearSelected.Visible = False
            btnCuePoint_ZoomTo.Visible = False
            btnCuePoint_SelectThisAndNext.Visible = False
        End If
    End With
    
    listCuePoints
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "btnCuePoint_ClearSelected_Click: " & Err.Description)
End Sub

Private Sub btnCuePoint_ZoomTo_Click()
On Error GoTo ErrorHandler
    
    Dim thisIndex As Integer
    Dim thisPosition As Long
    Dim thisPositionNext As Long
    
    If checkIsHardActionOn = False Then Exit Sub
    
    If (Not cuePointPositionArray) = True Then Exit Sub
    
    With flxCuePoints
        If .RowSel = 0 Then Exit Sub
        
        thisPosition = checkLongNumeric(.TextMatrix(.RowSel, 2))
        
        If thisPosition > 0 Then
            If .Rows > (.RowSel + 1) Then
                thisPositionNext = checkLongNumeric(.TextMatrix(.RowSel + 1, 2))
            Else
                thisPositionNext = -1
            End If
            
            'Debug.Print thisPosition & " " & thisPositionNext
            
            ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, thisPosition, thisPositionNext
        End If
    End With
    
    ActiveSoundEditor1.WaveformAnalyzer.ZoomToSelection BOOL_TRUE
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "btnCuePoint_ZoomTo_Click: " & Err.Description)
End Sub

Private Sub highlightThisCueRange(mousePositionInMs As Long)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    Dim startPos As Long
    Dim endPos As Long
    
    Dim lastStart As Long
    Dim lastEnd As Long
    Dim prevPos As Long
    
    Dim startFound As Boolean
    Dim endFound As Boolean
    
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    For i = 0 To UBound(cuePointPositionArray)
        If cuePointPositionArray(i) < mousePositionInMs Then
            If cuePointPositionArray(i) > startPos Then startPos = cuePointPositionArray(i)
        End If
    Next i
    
    For i = 0 To UBound(cuePointPositionArray)
        If cuePointPositionArray(i) > mousePositionInMs Then
            If endPos = 0 Then
                endPos = cuePointPositionArray(i)
            Else
                If cuePointPositionArray(i) < endPos Then endPos = cuePointPositionArray(i)
            End If
        End If
    Next i
    
    If endPos = 0 Then endPos = -1
    
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    If bSelectionAvailable = BOOL_TRUE And Abs(nBeginSelectionInMs - startPos) < 300 And (Abs(nEndSelectionInMs - endPos) < 300 Or endPos = -1) Then
        ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, mousePositionInMs, mousePositionInMs
        pctLeft.SetFocus
    Else
        ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, startPos, endPos
    End If
    
    
  
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "highlightThisCueRange: " & Err.Description)
End Sub

Private Sub btnCuePoint_SelectThisAndNext_Click()
On Error GoTo ErrorHandler
    
    Dim thisIndex As Integer
    Dim thisPosition As Long
    Dim thisPositionNext As Long
    
    If checkIsHardActionOn = False Then Exit Sub
    
    If (Not cuePointPositionArray) = True Then Exit Sub
    
    With flxCuePoints
        If .RowSel = 0 Then Exit Sub
        thisPosition = checkLongNumeric(.TextMatrix(.RowSel, 2))
        
        If thisPosition > 0 Then
            If .Rows > (.RowSel + 1) Then
                
                thisPositionNext = checkLongNumeric(.TextMatrix(.RowSel + 1, 2))
            Else
                thisPositionNext = -1
            End If
            
            ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, thisPosition, thisPositionNext
            
        End If
    End With
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "btnCuePoint_SelectThisAndNext_Click: " & Err.Description)
End Sub

Private Sub btnCuePoint_ClearAll_Click()
On Error GoTo ErrorHandler
    
    If checkIsHardActionOn = False Then Exit Sub
    
    If (Not cuePointPositionArray) = True Then Exit Sub
    
    clearCuePoints
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "btnCuePoint_ClearAll_Click: " & Err.Description)
End Sub

Private Sub addStoredCuePointsToArray(selMarkerFile As String)
On Error GoTo ErrorHandler
    
    Dim thisFile As String
    Dim thisLine As String
    
    Dim nrOfCuePoints As Integer
    Dim newIndex As Long
    
    Erase cuePointPositionArray
    
    thisFile = selMarkerFile
    
    DoEvents
      
    Open thisFile For Input As #1
    Do While Not EOF(1)
        Line Input #1, thisLine
        thisLine = Trim$(LCase(thisLine))
        'Debug.Print thisLine
        If InStr(1, thisLine, "uniqueid") > 0 Then
            ReDim Preserve cuePointPositionArray(newIndex)
            cuePointPositionArray(newIndex) = ActiveSoundEditor1.WaveformAnalyzer.VerticalLineGetPosition(newIndex + 1)
            newIndex = newIndex + 1
        End If
    Loop
    
    Close #1
     
    listCuePoints

Exit Sub
ErrorHandler:
    Close #1
    Call ErrorLogWrite("ERR", "addCuePointToArray: " & Err.Description & " " & Erl)
End Sub

Private Sub addCuePointToArray(ByVal newPosition As Long)
On Error GoTo ErrorHandler
    
    Dim newIndex As Long
    
    If newPosition = 0 Then Exit Sub
    
    If (Not cuePointPositionArray) = True Then
        newIndex = 0
    Else
        newIndex = UBound(cuePointPositionArray) + 1
    End If
     
    ReDim Preserve cuePointPositionArray(newIndex)
    cuePointPositionArray(newIndex) = newPosition
     
    ' actualize grid
    listCuePoints
    
    If ActiveSoundRecorder1.status = RECORD_STATUS_RECORDING Then Exit Sub
    If ActiveSoundEditor1.GetSoundDuration < newPosition Then Exit Sub
    
    'vertical line color: 2332223
    ActiveSoundEditor1.WaveformAnalyzer.VerticalLineAdd newIndex + 1, cuePointPositionArray(newIndex), vbWhite, LINE_MODE_DOTTED, 1
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "addCuePointToArray: " & Err.Description & " " & Erl)
End Sub

' during record, cue points are stored in array
Private Sub displayCuePointsFromArray()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    If (Not cuePointPositionArray) = True Then
    
    Else
        With ActiveSoundEditor1.WaveformAnalyzer
            For i = 0 To UBound(cuePointPositionArray)
                If getAvailableElementLong(cuePointPositionArray, CLng(i)) > 0 Then
                    .VerticalLineAdd i + 1, cuePointPositionArray(i), vbWhite, LINE_MODE_DOTTED, 1
                End If
            Next i
        End With
    End If
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "displayCuePointsFromArray: " & Err.Description)
End Sub

Private Sub clearCuePoints()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    btnCuePoint_ClearSelected.Visible = False
    btnCuePoint_ZoomTo.Visible = False
    btnCuePoint_SelectThisAndNext.Visible = False
    
    If (Not cuePointPositionArray) = True Then
    
    Else
        For i = 0 To UBound(cuePointPositionArray)
            If getAvailableElementLong(cuePointPositionArray, CLng(i)) > 0 Then
                ActiveSoundEditor1.WaveformAnalyzer.VerticalLineShow i + 1, BOOL_FALSE
                ActiveSoundEditor1.WaveformAnalyzer.VerticalLineRemove i + 1
            End If
        Next i
        
        Erase cuePointPositionArray
    End If
    
    listCuePoints

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "clearCuePoints: " & Err.Description)
End Sub

Private Sub actualizeCuePoints()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim lastIndex As Integer
    
    Dim thisCuePoint As Long
    
    btnCuePoint_ClearSelected.Visible = False
    btnCuePoint_ZoomTo.Visible = False
    btnCuePoint_SelectThisAndNext.Visible = False
    
    Erase cuePointPositionArray_temp
    
    If (Not cuePointPositionArray) = True Then
    
    Else
        lastIndex = UBound(cuePointPositionArray)
         
        'store in temp
        ReDim cuePointPositionArray_temp(lastIndex)
        For i = 0 To lastIndex
            thisCuePoint = getAvailableElementLong(cuePointPositionArray, CLng(i))
            If thisCuePoint > 0 Then
                cuePointPositionArray_temp(i) = thisCuePoint
            End If
        Next i
        
        For i = 0 To lastIndex
            thisCuePoint = getAvailableElementLong(cuePointPositionArray, CLng(i))
            ' if any
            If thisCuePoint > 0 Then
                If thisCuePoint > editedRangeStart Then
                    If thisCuePoint < editedRangeEnd Then  ' is in reduced range
                        clearSelectedCuePoint i
                    Else                                    ' is after reduced range
                        If editedWas = "cut" Then
                            cuePointPositionArray(i) = cuePointPositionArray(i) - editedDuration
                        ElseIf editedWas = "paste" Then
                            cuePointPositionArray(i) = cuePointPositionArray(i) + editedDuration
                        End If
                        ActiveSoundEditor1.WaveformAnalyzer.VerticalLineSetPosition i + 1, cuePointPositionArray(i)
                    End If
                End If
            End If
            
        Next i
    End If
    
    'Debug.Print editedWas & " duration: " & editedDuration
    
    ' reset variables that tells, edit is going on
    editedRangeStart = 0
    editedRangeEnd = 0
    editedWas = ""
    
    listCuePoints
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "actualizeCuePoints: " & Err.Description)
End Sub

Private Sub restoreCuePointsFromTemp()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim lastIndex As Integer
    Dim thisCuePoint As Long
    
    If (Not cuePointPositionArray_temp) = True Then
    
    Else
        clearCuePoints
        lastIndex = UBound(cuePointPositionArray_temp)
        ReDim cuePointPositionArray(lastIndex)
        For i = 0 To lastIndex
            thisCuePoint = getAvailableElementLong(cuePointPositionArray_temp, CLng(i))
            If thisCuePoint > 0 Then
                cuePointPositionArray(i) = thisCuePoint
                ActiveSoundEditor1.WaveformAnalyzer.VerticalLineSetPosition i + 1, thisCuePoint
            End If
        Next i
    End If
    
    listCuePoints
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "restoreCuePointsFromTemp: " & Err.Description)
End Sub

Private Sub clearSelectedCuePoint(Index As Integer)
On Error GoTo ErrorHandler

    cuePointPositionArray(Index) = 0
    ActiveSoundEditor1.WaveformAnalyzer.VerticalLineShow Index + 1, BOOL_FALSE
    ActiveSoundEditor1.WaveformAnalyzer.VerticalLineRemove Index + 1

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "clearSelectedCuePoint: " & Err.Description)
End Sub

'Private Sub sortCuePoints()
'On Error GoTo ErrorHandler
'
'    Dim sorted As Boolean
'    Dim I As Integer
'
'    Dim tempX As Long
'
'    sorted = False
'
'    Do While Not sorted
'        sorted = True
'        For I = 0 To UBound(cuePointPositionArray) - 1
'            If cuePointPositionArray(I) > cuePointPositionArray(I + 1) Then
'                tempX = cuePointPositionArray(I + 1)
'                cuePointPositionArray(I + 1) = cuePointPositionArray(I)
'                cuePointPositionArray(I) = tempX
'                sorted = False
'            End If
'        Next I
'    Loop
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "sortCuePoints: " & Err.Description & " " & Erl)
'End Sub

Private Function checkIsHardActionOn() As Boolean
On Error GoTo ErrorHandler:
    
    If commandPlaySelection.Visible = False Or CommandPlay.Visible = False Or CommandStartRec.Visible = False Then Exit Function
    
    checkIsHardActionOn = True
    
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIsHardActionOn: " & Err.Description & " " & Erl)
End Function

'Private Sub RemoveCueItemFromArray(ItemArray As Variant, ByVal ItemElement As Integer)
'
'    Dim lCtr As Integer
'    Dim lTop As Integer
'    Dim lBottom As Integer
'
'On Error GoTo ErrorHandler:
'
'
'    If Not IsArray(ItemArray) Then
'        'Err.Raise 13, , "Type Mismatch"
'        Exit Sub
'    End If
'
'    lTop = UBound(ItemArray)
'    lBottom = LBound(ItemArray)
'
'    If ItemElement < lBottom Or ItemElement > lTop Then
'        'Err.Raise 9, , "Subscript out of Range"
'        Exit Sub
'    End If
'
'    For lCtr = ItemElement To lTop - 1
'        ItemArray(lCtr) = ItemArray(lCtr + 1)
'    Next
'
'    ReDim Preserve ItemArray(lBottom To lTop - 1)
'
'    Exit Sub
'ErrorHandler:
'      'An error will occur if array is fixed
'        'Err.Raise Err.Number, , _
'           "You must pass a resizable array to this function"
'End Sub

Private Sub listCuePoints()
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim where As Integer
    Dim count As Integer
    
    With flxCuePoints
        .Clear
        .FixedRows = 1
        .FixedCols = 0
        .Rows = 2
        .Cols = 5
        .TextMatrix(0, 3) = "Markers"
        
        If (Not cuePointPositionArray) = True Then
        
        Else
            count = 1
            
            For i = 0 To UBound(cuePointPositionArray)
                If getAvailableElementLong(cuePointPositionArray, CLng(i)) > 0 Then
                    where = .Rows
                    .AddItem "", where
                    .TextMatrix(where, 0) = count
                    .TextMatrix(where, 1) = i ' + 1
                    .TextMatrix(where, 2) = cuePointPositionArray(i)
                    
                    .Row = where
                    .Col = 3
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 3) = GetShortTimeWithMS(cuePointPositionArray(i))
                    .TextMatrix(where, 4) = Format(cuePointPositionArray(i), "00000000000000")
                    count = count + 1
                End If
            Next i
            
            .RemoveItem 1
            
            .Row = 1
            .RowSel = .Rows - 1
            .Col = 4
            .Sort = flexSortStringAscending
            
            .TopRow = .Rows - 1
        End If
    End With
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "listCuePositions: " & Err.Description & " " & Erl)
End Sub

Private Sub flxCuePoints_Click()
On Error GoTo ErrorHandler
    
'    Dim thisPosition As Long
'
'    With flxCuePoints
'        If .RowSel = 0 Then Exit Sub
'
'        thisPosition = checkLongNumeric(.TextMatrix(.RowSel, 1))
'        If thisPosition > 0 Then
'            ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, thisPosition, thisPosition
'            btnCuePoint_ClearSelected.Enabled = True
'
'            If editorActionIs = "play" Then
'                ActiveSoundEditor1.PlaySoundRange thisPosition, -1 ' <> ERR_NOERROR Then MsgBox getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
'            End If
'        End If
'    End With
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "flxCuePoints_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub flxCuePoints_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim thisPosition As Long
    
    With flxCuePoints
        If .RowSel = 0 Then Exit Sub
        
        thisPosition = checkLongNumeric(.TextMatrix(.RowSel, 2))
        If thisPosition > 0 Then
            ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, thisPosition, thisPosition
            btnCuePoint_ClearSelected.Visible = True
            
            btnCuePoint_ClearSelected.Caption = .TextMatrix(.RowSel, 0)
            btnCuePoint_ZoomTo.Caption = .TextMatrix(.RowSel, 0)
            If (.RowSel + 1) < .Rows Then
                btnCuePoint_ZoomTo.Caption = .TextMatrix(.RowSel, 0) & "-" & .TextMatrix(.RowSel + 1, 0)
                btnCuePoint_SelectThisAndNext.Caption = btnCuePoint_ZoomTo.Caption
            Else
                btnCuePoint_ZoomTo.Caption = .TextMatrix(.RowSel, 0) & "- ..."
                btnCuePoint_SelectThisAndNext.Caption = btnCuePoint_ZoomTo.Caption
            End If
            
            btnCuePoint_ZoomTo.Visible = True
            btnCuePoint_SelectThisAndNext.Visible = True
            
            If Button = 2 Then
                If editorActionIs <> "record" Or editorActionIs <> "record paused" Then
                    playSoundInRange thisPosition, -1
                End If
            Else
                If editorActionIs = "play" Then stopPlay
            End If
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxCuePoints_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub resizeCuePointsGrid()
10    On Error GoTo ErrorHandler
          
20        With flxCuePoints
30            .ColWidth(0) = 400
40            .ColWidth(1) = 0 '400
50            .ColWidth(2) = 0
60            .ColWidth(4) = 0    ' formatted lenght for sorting
70            .ColWidth(3) = (.Width * Screen.TwipsPerPixelX) - 410
80        End With
          
90    Exit Sub
ErrorHandler:
100           Call ErrorLogWrite("ERR", "resizeCuePointsGrid: " & Err.Description & " " & Erl)
End Sub
