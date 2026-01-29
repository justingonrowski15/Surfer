VERSION 5.00
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Object = "{3E2E5A60-5763-11D5-A29B-F938E4C62136}#10.5#0"; "levelm.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frm42JinglePalette 
   BorderStyle     =   0  'None
   ClientHeight    =   8310
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   16095
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   554
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1073
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pctSpaceJingleCart 
      Appearance      =   0  'Flat
      BackColor       =   &H000080FF&
      ForeColor       =   &H80000008&
      Height          =   8295
      Left            =   0
      Picture         =   "frm42JinglePalette.frx":0000
      ScaleHeight     =   551
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1055
      TabIndex        =   0
      Top             =   0
      Width           =   15855
      Begin VB.PictureBox cntJingleCart_Peek 
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         Height          =   7455
         Left            =   15360
         Picture         =   "frm42JinglePalette.frx":9644
         ScaleHeight     =   497
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   30
         TabIndex        =   20
         Top             =   0
         Width           =   450
         Begin levelm.LevelMeter LevelMeter2 
            Height          =   3780
            Left            =   240
            Top             =   120
            Width           =   135
            _ExtentX        =   238
            _ExtentY        =   6668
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
            Height          =   3780
            Left            =   60
            Top             =   120
            Width           =   135
            _ExtentX        =   238
            _ExtentY        =   6668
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
      End
      Begin VB.PictureBox cntJingleCart_Settings 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   7335
         Left            =   11160
         Picture         =   "frm42JinglePalette.frx":9E18
         ScaleHeight     =   487
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   218
         TabIndex        =   1
         Top             =   120
         Width           =   3300
         Begin VB.Timer tmrAdmin 
            Enabled         =   0   'False
            Interval        =   100
            Left            =   2640
            Top             =   4200
         End
         Begin VB.Timer tmrPause 
            Enabled         =   0   'False
            Interval        =   300
            Left            =   2520
            Top             =   3000
         End
         Begin MSComctlLib.ImageList imlJinglesBackground 
            Left            =   1080
            Top             =   4080
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            ImageWidth      =   808
            ImageHeight     =   96
            MaskColor       =   12632256
            _Version        =   393216
            BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
               NumListImages   =   4
               BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":DA8B
                  Key             =   ""
               EndProperty
               BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":E12C
                  Key             =   ""
               EndProperty
               BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":E81F
                  Key             =   ""
               EndProperty
               BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":EEC0
                  Key             =   ""
               EndProperty
            EndProperty
         End
         Begin MSComctlLib.ImageList imlGroupButtons 
            Left            =   240
            Top             =   4080
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            ImageWidth      =   30
            ImageHeight     =   30
            MaskColor       =   12632256
            _Version        =   393216
            BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
               NumListImages   =   33
               BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":F5B3
                  Key             =   ""
               EndProperty
               BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":F7B6
                  Key             =   ""
               EndProperty
               BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":FA93
                  Key             =   ""
               EndProperty
               BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":FCA9
                  Key             =   ""
               EndProperty
               BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":FFAF
                  Key             =   ""
               EndProperty
               BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":101BF
                  Key             =   ""
               EndProperty
               BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":104C5
                  Key             =   ""
               EndProperty
               BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":106CA
                  Key             =   ""
               EndProperty
               BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":109B5
                  Key             =   ""
               EndProperty
               BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":10BC9
                  Key             =   ""
               EndProperty
               BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":10EA8
                  Key             =   ""
               EndProperty
               BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":110CB
                  Key             =   ""
               EndProperty
               BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":113D0
                  Key             =   ""
               EndProperty
               BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":115DD
                  Key             =   ""
               EndProperty
               BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":118DA
                  Key             =   ""
               EndProperty
               BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":11B03
                  Key             =   ""
               EndProperty
               BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":11E09
                  Key             =   ""
               EndProperty
               BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":12022
                  Key             =   ""
               EndProperty
               BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":12332
                  Key             =   ""
               EndProperty
               BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":1257A
                  Key             =   ""
               EndProperty
               BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":12883
                  Key             =   ""
               EndProperty
               BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":12A85
                  Key             =   ""
               EndProperty
               BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":12C78
                  Key             =   ""
               EndProperty
               BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":12E77
                  Key             =   ""
               EndProperty
               BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":13063
                  Key             =   ""
               EndProperty
               BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":133E7
                  Key             =   ""
               EndProperty
               BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":13745
                  Key             =   ""
               EndProperty
               BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":13A3D
                  Key             =   ""
               EndProperty
               BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":13D0D
                  Key             =   ""
               EndProperty
               BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":141FB
                  Key             =   ""
               EndProperty
               BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":14697
                  Key             =   ""
               EndProperty
               BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":149A3
                  Key             =   ""
               EndProperty
               BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":14C17
                  Key             =   ""
               EndProperty
            EndProperty
         End
         Begin VB.ComboBox cboJingleSetAsGroup 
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
            Height          =   360
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   3480
            Width           =   2775
         End
         Begin AIFCmp1.asxPanel asxJingleTime 
            Height          =   1425
            Left            =   240
            Top             =   120
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   2514
            BorderStyle     =   0
            BorderLeft      =   0   'False
            BorderTop       =   0   'False
            BorderRight     =   0   'False
            BorderBottom    =   0   'False
            Picture         =   "frm42JinglePalette.frx":14EBE
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            Caption         =   "00:00"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "DS-Digital"
               Size            =   48
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   13809664
            CaptionAlignment=   1
            Begin VB.Label lblSelectedRadio 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "XXXXXXXXXXXXXXXXXXXXXXX"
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
               Height          =   375
               Left            =   120
               TabIndex        =   3
               Top             =   1080
               Visible         =   0   'False
               Width           =   1455
            End
         End
         Begin AIFCmp1.asxPowerButton btnJingleView 
            Height          =   435
            Index           =   0
            Left            =   120
            TabIndex        =   4
            Top             =   6720
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   767
            FocusStyle      =   2
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Picture         =   "frm42JinglePalette.frx":151E7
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
         Begin AIFCmp1.asxPowerButton btnJingleView 
            Height          =   435
            Index           =   1
            Left            =   960
            TabIndex        =   5
            Top             =   6720
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   767
            FocusStyle      =   2
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Picture         =   "frm42JinglePalette.frx":15785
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
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   9
            Left            =   1920
            TabIndex        =   6
            Top             =   2400
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":15A7D
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   8
            Left            =   1320
            TabIndex        =   7
            Top             =   2400
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":15C96
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   7
            Left            =   720
            TabIndex        =   8
            Top             =   2400
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":15EBF
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   6
            Left            =   120
            TabIndex        =   9
            Top             =   2430
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":160CC
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   5
            Left            =   2520
            TabIndex        =   10
            Top             =   1800
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":162EF
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   4
            Left            =   1920
            TabIndex        =   11
            Top             =   1800
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":16503
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   3
            Left            =   1320
            TabIndex        =   12
            Top             =   1800
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":16708
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   2
            Left            =   720
            TabIndex        =   13
            Top             =   1800
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":16918
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   1
            Left            =   120
            TabIndex        =   14
            Top             =   1800
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   8421504
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":16B2E
            Caption         =   " "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnJingleGroup 
            Height          =   450
            Index           =   10
            Left            =   2520
            TabIndex        =   15
            Top             =   2400
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   794
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   8421504
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnJingleAutoLoad 
            Height          =   435
            Left            =   1800
            TabIndex        =   16
            Top             =   6720
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   767
            FocusStyle      =   2
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   0
            Picture         =   "frm42JinglePalette.frx":16D31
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
         Begin AIFCmp1.asxPowerButton btnJingleSetAs 
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   17
            Top             =   3000
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   65535
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Picture         =   "frm42JinglePalette.frx":1721F
            Caption         =   "S"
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
         Begin AIFCmp1.asxPowerButton btnJingleSetAs 
            Height          =   375
            Index           =   1
            Left            =   720
            TabIndex        =   18
            Top             =   3000
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   65280
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Picture         =   "frm42JinglePalette.frx":17421
            Caption         =   "V"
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
         Begin MSComctlLib.ImageList imlJinglesMiniButtons 
            Left            =   1800
            Top             =   4080
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            ImageWidth      =   30
            ImageHeight     =   29
            MaskColor       =   12632256
            _Version        =   393216
            BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
               NumListImages   =   7
               BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":17620
                  Key             =   ""
               EndProperty
               BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":178AC
                  Key             =   ""
               EndProperty
               BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":17ABC
                  Key             =   ""
               EndProperty
               BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":17D45
                  Key             =   ""
               EndProperty
               BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":17F78
                  Key             =   ""
               EndProperty
               BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":18162
                  Key             =   ""
               EndProperty
               BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frm42JinglePalette.frx":183B2
                  Key             =   ""
               EndProperty
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnJinglePause 
            Height          =   375
            Left            =   1320
            TabIndex        =   101
            Top             =   3000
            Width           =   390
            _ExtentX        =   688
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   65280
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Picture         =   "frm42JinglePalette.frx":186BE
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
      Begin VB.PictureBox cntJingleCart_Buttons 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   8055
         Left            =   0
         Picture         =   "frm42JinglePalette.frx":18932
         ScaleHeight     =   535
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   695
         TabIndex        =   19
         Top             =   0
         Width           =   10455
         Begin VB.Frame fraMainProgressbar 
            BackColor       =   &H00000080&
            BorderStyle     =   0  'None
            Caption         =   "Frame1"
            Height          =   1215
            Left            =   1200
            TabIndex        =   102
            Top             =   3840
            Visible         =   0   'False
            Width           =   5295
            Begin AIFCmp1.asxToolButton cmdStopAction 
               Height          =   255
               Left            =   4560
               Top             =   360
               Visible         =   0   'False
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   450
               BackColor       =   255
               BorderStyle     =   3
               Caption         =   "STOP"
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
            Begin CCRProgressBar6.ccrpProgressBar pgbMainProgressBar 
               Height          =   255
               Left            =   240
               Top             =   720
               Width           =   4935
               _ExtentX        =   8705
               _ExtentY        =   450
               BackColor       =   128
               FillColor       =   65535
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
            Begin AIFCmp1.asxPanel asxMainProgressbar 
               Height          =   255
               Left            =   0
               Top             =   0
               Width           =   5895
               _ExtentX        =   10398
               _ExtentY        =   450
               BackColor       =   8438015
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
               CaptionAlignment=   3
            End
            Begin VB.Label lblMainProgressAction 
               BackStyle       =   0  'Transparent
               Caption         =   "-"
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
               Left            =   240
               TabIndex        =   103
               Top             =   360
               Width           =   4935
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   20
            Left            =   4320
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   21
            Top             =   6720
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   20
               Left            =   3840
               TabIndex        =   22
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   20
               Left            =   4440
               TabIndex        =   23
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   20
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1EAB4
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   20
               Left            =   480
               TabIndex        =   24
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   19
            Left            =   7320
            OLEDropMode     =   1  'Manual
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   97
            Top             =   840
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   19
               Left            =   3840
               TabIndex        =   98
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   19
               Left            =   4440
               TabIndex        =   99
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   19
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1ECDD
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   19
               Left            =   480
               TabIndex        =   100
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   18
            Left            =   0
            OLEDropMode     =   1  'Manual
            ScaleHeight     =   97
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   345
            TabIndex        =   93
            Top             =   0
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   18
               Left            =   3840
               TabIndex        =   94
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   18
               Left            =   4440
               TabIndex        =   95
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   18
               Left            =   3480
               Top             =   240
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1EF06
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   18
               Left            =   480
               TabIndex        =   96
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   17
            Left            =   360
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   89
            Top             =   6120
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   17
               Left            =   3840
               TabIndex        =   90
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   17
               Left            =   4440
               TabIndex        =   91
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   17
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1F12F
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   17
               Left            =   480
               TabIndex        =   92
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   16
            Left            =   240
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   85
            Top             =   4800
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   16
               Left            =   3840
               TabIndex        =   86
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   16
               Left            =   4440
               TabIndex        =   87
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   16
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1F358
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   16
               Left            =   480
               TabIndex        =   88
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   15
            Left            =   0
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   81
            Top             =   3360
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   15
               Left            =   3840
               TabIndex        =   82
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   15
               Left            =   4440
               TabIndex        =   83
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   15
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1F581
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   15
               Left            =   480
               TabIndex        =   84
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   14
            Left            =   0
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   77
            Top             =   2280
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   14
               Left            =   3840
               TabIndex        =   78
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   14
               Left            =   4440
               TabIndex        =   79
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   14
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1F7AA
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   14
               Left            =   480
               TabIndex        =   80
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   13
            Left            =   8520
            ScaleHeight     =   97
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   345
            TabIndex        =   73
            Top             =   3720
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   13
               Left            =   3840
               TabIndex        =   74
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   13
               Left            =   4440
               TabIndex        =   75
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   13
               Left            =   3480
               Top             =   240
               Width           =   75
               _ExtentX        =   132
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1F9D3
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   13
               Left            =   480
               TabIndex        =   76
               Top             =   240
               Visible         =   0   'False
               Width           =   2775
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   12
            Left            =   0
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   69
            Top             =   0
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   12
               Left            =   3840
               TabIndex        =   70
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   12
               Left            =   4440
               TabIndex        =   71
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   12
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1FBFC
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   12
               Left            =   480
               TabIndex        =   72
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   11
            Left            =   2520
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   65
            Top             =   6120
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   11
               Left            =   3840
               TabIndex        =   66
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   11
               Left            =   4440
               TabIndex        =   67
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   11
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":1FE25
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   11
               Left            =   480
               TabIndex        =   68
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   10
            Left            =   2400
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   61
            Top             =   4800
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   10
               Left            =   3840
               TabIndex        =   62
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   10
               Left            =   4440
               TabIndex        =   63
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   10
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":2004E
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   10
               Left            =   480
               TabIndex        =   64
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   9
            Left            =   2160
            ScaleHeight     =   97
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   345
            TabIndex        =   57
            Top             =   3360
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   9
               Left            =   3840
               TabIndex        =   58
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   9
               Left            =   4440
               TabIndex        =   59
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   9
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":20277
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   9
               Left            =   480
               TabIndex        =   60
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   8
            Left            =   2160
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   53
            Top             =   2280
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   8
               Left            =   3840
               TabIndex        =   54
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   8
               Left            =   4440
               TabIndex        =   55
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   8
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":204A0
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   8
               Left            =   480
               TabIndex        =   56
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   7
            Left            =   960
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   49
            Top             =   1440
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   7
               Left            =   3840
               TabIndex        =   50
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   7
               Left            =   4440
               TabIndex        =   51
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   7
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":206C9
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   7
               Left            =   240
               OLEDropMode     =   1  'Manual
               TabIndex        =   52
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   6
            Left            =   2160
            ScaleHeight     =   97
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   345
            TabIndex        =   45
            Top             =   0
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   6
               Left            =   3840
               TabIndex        =   46
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   6
               Left            =   4440
               TabIndex        =   47
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   6
               Left            =   3840
               Top             =   240
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":208F2
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   6
               Left            =   480
               TabIndex        =   48
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   5
            Left            =   360
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   41
            Top             =   6120
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   5
               Left            =   3840
               TabIndex        =   42
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   5
               Left            =   4440
               TabIndex        =   43
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   5
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":20B1B
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   5
               Left            =   480
               TabIndex        =   44
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   4
            Left            =   240
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   37
            Top             =   4800
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   4
               Left            =   3840
               TabIndex        =   38
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   4
               Left            =   4440
               TabIndex        =   39
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   4
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":20D44
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   4
               Left            =   480
               TabIndex        =   40
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   3
            Left            =   0
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   33
            Top             =   3360
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   3
               Left            =   3840
               TabIndex        =   34
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   3
               Left            =   4440
               TabIndex        =   35
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   3
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":20F6D
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   3
               Left            =   480
               TabIndex        =   36
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   2
            Left            =   0
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   29
            Top             =   2280
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   2
               Left            =   3840
               TabIndex        =   30
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   2
               Left            =   4440
               TabIndex        =   31
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   2
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":21196
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   2
               Left            =   480
               TabIndex        =   32
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
         Begin VB.PictureBox btnJingleButton 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   1455
            Index           =   1
            Left            =   8280
            ScaleHeight     =   1455
            ScaleWidth      =   5175
            TabIndex        =   25
            Top             =   5400
            Visible         =   0   'False
            Width           =   5175
            Begin AIFCmp1.asxPowerButton btnAddJingle 
               Height          =   450
               Index           =   1
               Left            =   3840
               TabIndex        =   26
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPowerButton btnDeleteJingle 
               Height          =   450
               Index           =   1
               Left            =   4440
               TabIndex        =   27
               Top             =   720
               Visible         =   0   'False
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   794
               FocusStyle      =   2
               BackColor       =   6114371
               HighlightColor  =   16777215
               HighlightDkColor=   16777215
               ShadowColor     =   16777215
               ShadowDkColor   =   16777215
               BorderStyle     =   0
               Caption         =   " "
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
            Begin AIFCmp1.asxPanel asxJingleButton 
               Height          =   375
               Index           =   1
               Left            =   3480
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   661
               BorderStyle     =   0
               Picture         =   "frm42JinglePalette.frx":213BF
               Caption         =   "00:00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   11.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16777215
            End
            Begin VB.Label lblJingleButton 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               Caption         =   "Label1"
               ForeColor       =   &H80000008&
               Height          =   735
               Index           =   1
               Left            =   480
               TabIndex        =   28
               Top             =   240
               Visible         =   0   'False
               Width           =   3975
            End
         End
      End
   End
End
Attribute VB_Name = "frm42JinglePalette"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WithEvents dsCmDlg As ccrpFileDialogDLL
Attribute dsCmDlg.VB_VarHelpID = -1


Private WithEvents tmrJingles As ccrpTimer
Attribute tmrJingles.VB_VarHelpID = -1
Private WithEvents tmrAutoLoad As ccrpTimer
Attribute tmrAutoLoad.VB_VarHelpID = -1

Private peekLevelJingles As Long

Private peekLevLeftJingles As Long
Private peekLevRightJingles As Long

Private pauseTime As Long
Private timeBeforePause As String
Private pausedMode As Boolean


Private formLoaded As Boolean
Private doNotUpdateCBO As Boolean

'If ID > 0 Then
'        ' jingles related
'        lblSelectedRadio.Caption = getThisRadio(metaDataRadioOwnerIs)
'        defPlaylistFileName = getThisRadio(metaDataRadioOwnerIs)
'        Call btnJingleGroup_Click(1)
'    End If

Private Sub btnJingleSetAs_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    doNotUpdateCBO = True
        
    If Index = 0 Then
        Set btnJingleSetAs(0).Picture = Me.imlGroupButtons.ListImages(22).Picture '21,22
        Set btnJingleSetAs(1).Picture = Me.imlGroupButtons.ListImages(23).Picture '23, 24
      
      
        Call getJingleGroupsToCBO(cboJingleSetAsGroup)
        Call SelectItemData(Me.cboJingleSetAsGroup, defSurferJinglesImportCategory_Jingles)
    
        jingleSetAsFlag = "S"
      
        defSurferJinglesImportInto = "S"
    Else
        Set btnJingleSetAs(0).Picture = Me.imlGroupButtons.ListImages(21).Picture '21,22
        Set btnJingleSetAs(1).Picture = Me.imlGroupButtons.ListImages(24).Picture '23, 24
      
         Call getVoiceGroupsToCBO(cboJingleSetAsGroup)
         Call SelectItemData(Me.cboJingleSetAsGroup, defSurferJinglesImportCategory_Voices)
    
         jingleSetAsFlag = "V"
      
         defSurferJinglesImportInto = "V"
     End If
        
     Call sWriteINI2("Cart", "ImportTo", defSurferJinglesImportInto, INIFileNameThisApp)
     
     doNotUpdateCBO = False
     
Exit Sub
ErrorHandler:
    doNotUpdateCBO = False
    Call ErrorLogWrite("ERR", "btnJingleView_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub cboJingleSetAsGroup_Click()
On Error GoTo ErrorHandler
    
    If formLoaded = False Then Exit Sub
    If doNotUpdateCBO = True Then Exit Sub
    
    If defSurferJinglesImportInto = "S" Then
        defSurferJinglesImportCategory_Jingles = cboJingleSetAsGroup.ItemData(cboJingleSetAsGroup.ListIndex)
    Else
        defSurferJinglesImportCategory_Voices = cboJingleSetAsGroup.ItemData(cboJingleSetAsGroup.ListIndex)
    End If
    
    Call sWriteINI2("Cart", "JingleCat", str(defSurferJinglesImportCategory_Jingles), INIFileNameThisApp)
    Call sWriteINI2("Cart", "VoiceCat", str(defSurferJinglesImportCategory_Voices), INIFileNameThisApp)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboJingleSetAsGroup_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnJingleView_Click(Index As Integer)
On Error GoTo ErrorHandler
   
    Dim i As Integer
    
    ' reset
    'btnJingleView(0).backColor = &H8000000F
    'btnJingleView(1).backColor = &H8000000F
    
    If Index = 0 Then
        Set btnJingleView(0).Picture = Me.imlGroupButtons.ListImages(26).Picture '25, 26
        Set btnJingleView(1).Picture = Me.imlGroupButtons.ListImages(27).Picture '27, 28
        
        For i = 1 To 20
            Set btnJingleButton(i).Picture = Me.imlJinglesBackground.ListImages(1).Picture '25, 26
        Next i
    Else
        Set btnJingleView(0).Picture = Me.imlGroupButtons.ListImages(25).Picture '25, 26
        Set btnJingleView(1).Picture = Me.imlGroupButtons.ListImages(28).Picture '27, 28
        
        For i = 1 To 20
            Set btnJingleButton(i).Picture = Me.imlJinglesBackground.ListImages(2).Picture '25, 26
        Next i
    End If
    
    jingleView = Index
    
    Call setJingleView(jingleView)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJingleView_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnJingleAutoLoad_Click()
On Error GoTo ErrorHandler
    
    jinglesAutoLoad = Not jinglesAutoLoad
    
    If jinglesAutoLoad = True Then
        Set btnJingleAutoLoad.Picture = Me.imlGroupButtons.ListImages(30).Picture '29, 30
        tmrAutoLoad.Enabled = True
    Else
        Set btnJingleAutoLoad.Picture = Me.imlGroupButtons.ListImages(29).Picture '29, 30
        tmrAutoLoad.Enabled = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJingleAutoLoad_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdJingleMode_Click(Index As Integer)
On Error GoTo ErrorHandler

'    If cntOptionsContainer.Visible = True Then Call setTopDisplay(2)
'
'    If Index = 0 Then
'        jinglePlayMode = 1
'        cmdJingleMode(0).Visible = False
'        cmdJingleMode(1).Visible = True
'        'cmdJingleMode.backColor = vbYellow
'        'cmdJingleMode.Caption = "DR"
'    Else
'        jinglePlayMode = 0
'        cmdJingleMode(0).Visible = True
'        cmdJingleMode(1).Visible = False
'    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdJingleMode_Click: " & "  " & Err.Number)
End Sub






'Private Sub btnjingleButton_DragDrop(Index As Integer, Source As Control, X As Single, Y As Single)
'On Error GoTo ErrorHandler
'
'    If Source.name = "btnJingleButton" Then Exit Sub
'    If Left$(Source.name, 3) <> "flx" Then Exit Sub
'
'    Select Case Source.name
'        Case "flxRecords"
'            Call AddRecordsToJingles(Index)
'        Case "flxMp3"
'            Call AddMp3ToJingles(Index)
'        Case "flxSignals"
'            Call AddSignalToJingles(Index)
'        Case "flxVoices"
'            Call AddVoiceToJingles(Index)
'        Case Else
'            Exit Sub
'    End Select
'
'    If jingleOpenedGroup < 10 Then
'        Call saveJingle(thisRadioID, jingleOpenedGroup, Index)
'    Else
'        Call saveDynamicJingle(Index)
'    End If
'
'    Call btnJingleGroup_Click(jingleOpenedGroup)
'    Call resetSSource(Source)
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "To Jingles drag drop: " & "  " & Err.Number)
'End Sub

Public Sub btnJingleGroup_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    'Debug.Print "btnJingleGroup_Click: " & Index
    
    If jingleStarted > 0 Then
        Debug.Print "jingleStarted"
        Exit Sub
    End If

    jingleOpenedGroup = Index
     
    ' clear
    If Index <> 1 Then Set btnJingleGroup(1).Picture = Me.imlGroupButtons.ListImages(1).Picture
    If Index <> 2 Then Set btnJingleGroup(2).Picture = Me.imlGroupButtons.ListImages(3).Picture
    If Index <> 3 Then Set btnJingleGroup(3).Picture = Me.imlGroupButtons.ListImages(5).Picture
    If Index <> 4 Then Set btnJingleGroup(4).Picture = Me.imlGroupButtons.ListImages(7).Picture
    If Index <> 5 Then Set btnJingleGroup(5).Picture = Me.imlGroupButtons.ListImages(9).Picture
    If Index <> 6 Then Set btnJingleGroup(6).Picture = Me.imlGroupButtons.ListImages(11).Picture
    If Index <> 7 Then Set btnJingleGroup(7).Picture = Me.imlGroupButtons.ListImages(13).Picture
    If Index <> 8 Then Set btnJingleGroup(8).Picture = Me.imlGroupButtons.ListImages(15).Picture
    If Index <> 9 Then Set btnJingleGroup(9).Picture = Me.imlGroupButtons.ListImages(17).Picture
    If Index <> 10 Then Set btnJingleGroup(10).Picture = Me.imlGroupButtons.ListImages(19).Picture
    
    ' set
    
    Select Case Index
        Case 1
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(2).Picture
        Case 2
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(4).Picture
        
        Case 3
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(6).Picture
        Case 4
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(8).Picture
        Case 5
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(10).Picture
        Case 6
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(12).Picture
        Case 7
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(14).Picture
        Case 8
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(16).Picture
        Case 9
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(18).Picture
        Case 10
            Set btnJingleGroup(Index).Picture = Me.imlGroupButtons.ListImages(20).Picture
    
    End Select
    
    'For I = 1 To 10 '11
        
        
        'btnJingleGroup(I).backColor = &H8000000F
        'btnJingleGroup(I).TextColor = vbBlack
    'Next I
    
    clearJingles
    
    If Index < 10 Then
        'btnJingleGroup(Index).backColor = &HFFFF&     '&H808080
        'btnJingleGroup(Index).TextColor = vbBlack
        
        Call openJingles(thisRadioID, Index)
    Else
        If Index = 10 Then
            'btnJingleGroup(Index).backColor = &H808080
            'btnJingleGroup(Index).TextColor = &HFFFFFF
            
            Call openDynamicJingles
        ElseIf Index = 11 Then
            'btnJingleGroup(Index).backColor = &HFF00&
            'btnJingleGroup(Index).TextColor = &HFFFFFF
    
            'Call openVoiceJingles
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJingleGroup_Click: " & "  " & Err.Number & " " & Erl)
End Sub

Private Sub btnJingleButton_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    'if play mode do nothing
    If jinglePlayMode = 0 Then Exit Sub
    
    selScroll = "jinglepalette"
    
    If Button = 1 Then
        If jingleFlag(Index) = "S" Or jingleFlag(Index) = "M" Or jingleFlag(Index) = "V" Then
            jingleSelectedMoveIndex = Index
            jingleMove = True
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJingleButton_MouseDown: " & Err.Number)
End Sub

Private Sub btnJingleButton_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If Button = 1 And jingleMove = True Then
        btnJingleButton(Index).Drag vbBeginDrag
        jingleMove = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJingleButton_MouseMove: " & Err.Number)
End Sub

Private Sub btnJingleButton_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    'if play mode do nothing
    If jinglePlayMode = 1 Then Exit Sub
    jingleMove = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJingleButton_MouseUp: " & Err.Number)
End Sub



Private Sub lblJingleButton_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    btnJingleButton_Click (Index)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "lblJingleButton_Click: " & Err.Number)
End Sub

Private Sub btnJingleButton_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim jingleFile As String
    
    
    If Trim(jingleFlag(Index)) = "" Then Exit Sub
    If jingleIsCopiing = True Then Exit Sub
    
    ' in drag'n'drop mode don't play
    If jinglePlayMode = 1 Then Exit Sub
    
    jingleFile = getTotalPathBySoundPath(jingleFlag(Index), jinglePath(Index))
    
    If sFileExist(jingleFile) = False Then
        Call ErrorLogWrite("CATCH-ERR", sysCaptions_common_warning(19) & " " & jingleFile)
        Exit Sub
    End If

    ' play jingle
    If btnJingleButton(Index).Tag <> "play" Then
        
        If jingleStarted > 0 Then Call offJingle(jingleStarted)
        
        'If setJingleDevice() = False Then Exit Sub
        
        'If lastDeviceNR <> 2 Then Call setPFLDevice
        
        setJingleDevice
        If (BASS_ChannelIsActive(jingleHandle)) Then Call BASS_StreamFree(jingleHandle)
        jingleHandle = BASS_StreamCreateFile(False, StrPtr(jingleFile), 0, 0, BASS_STREAM_AUTOFREE)
        
        
        'jingleHandle = BASS_StreamCreateFile(BASSFALSE, StrPtr(jingleFile), 0, 0, BASS_STREAM_AUTOFREE)
        'Call BASS_ChannelSetAttribute(jingleHandle, BASS_ATTRIB_VOL, jingleVolume(Index) / 100)
        
        If (BASS_ChannelPlay(jingleHandle, BASSFALSE) = 0) Then
            btnJingleButton(Index).Tag = ""
            
            Call ErrorLogWrite("CATCH-ERR", "can't play jingle:   " & jingleFile & " " & getErrorCode(BASS_ErrorGetCode))
            'Call LogWrite(defPlaylistFileName, 0, Track_action_PlayTime(2), "X", "No Play", "Jingle " & jingleFile & " " & getErrorCode(BASS_ErrorGetCode), 0, 0, 0, 0, 0, 0, 0, "")
        Else
            btnJingleButton(Index).Tag = "play"
            
            'btnJingleButton(Index).backColor = asxJingleButton(Index).backColor
            'btnJingleButton(Index).TextColor = getThisJinglePlayedForeColor(jingleFlag(Index))
            Call setProperJingleBackGround(Index, True)
            
            
            asxJingleButton(Index).backColor = vbWhite
            'asxJingleButton(Index).ForeColor = vbBlack
                
            ' last played jingle (for adjusting volume)
            jingleStarted = Index
            
            tmrJingles.Enabled = True
            
            'Call logAction(defPlaylistFileName, NormalToUnix(Now), jingleFlag(index), jingleID(index), 0, 0)
            
        End If
        'cntButtonHolder_Browser.SetFocus
        'cntCaptionBar.SetFocus
   Else
       If defSurferJinglesPausedMode = 1 Then
            If (BASS_ChannelIsActive(jingleHandle)) = BASS_ACTIVE_PLAYING Then
                tmrJingles.Enabled = False
                BASS_ChannelPause jingleHandle
                showPause True
            ElseIf (BASS_ChannelIsActive(jingleHandle)) = BASS_ACTIVE_PAUSED Then
                showPause False
                
                BASS_ChannelPlay jingleHandle, BASSFALSE
                tmrJingles.Enabled = True
            
            Else
                Call offJingle(Index)
            End If
       Else
            ' stop jingle
            Call offJingle(Index)
       End If
        
        ' must be allways visible
       'cntCaptionBar.SetFocus
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnjingleButton_Click:   " & Err.Description & " " & Erl)
End Sub

Private Sub btnJinglePause_Click()
On Error GoTo ErrorHandler
    
    If defSurferJinglesPausedMode = 1 Then
        defSurferJinglesPausedMode = 0
    Else
        defSurferJinglesPausedMode = 1
    End If
    
    setPausedModeLayout
    
    Call sWriteINI2("Mode", "Paused", str(defSurferJinglesPausedMode), INIFileNameThisApp)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnJinglePause_Click:   " & Err.Description & " " & Erl)
End Sub


Private Sub setPausedModeLayout()
On Error GoTo ErrorHandler
    
    If defSurferJinglesPausedMode = 1 Then
        Set btnJinglePause.Picture = imlGroupButtons.ListImages(33).Picture
    Else
        Set btnJinglePause.Picture = imlGroupButtons.ListImages(32).Picture
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPausedModeLayout:   " & Err.Description & " " & Erl)
End Sub

Private Sub setJingleImportTo()
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setJingleImportTo:   " & Err.Description & " " & Erl)
End Sub

Private Sub lblJingleButton_OLEDragDrop(Index As Integer, data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim thisDestRow As Integer
    Dim commandText As String
    
    If data.GetFormat(vbCFText) Then
        commandText = data.GetData(vbCFText)
        If Left$(commandText, 16) <> "TRANSFER_browser" Then Exit Sub
         
        Call frm42SoundBrowser.extractDragCommand("jinglepalette", Index, "", -1, -1, commandText)
    ElseIf data.GetFormat(vbCFFiles) Then
        processAndDragnDropThisFileIntoJingles "jinglepalette", Index, data.Files(1)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "To Jingles drag drop: " & "  " & Err.Number)
End Sub

Private Sub btnJingleButton_OLEDragDrop(Index As Integer, data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim thisDestRow As Integer
    Dim commandText As String
    
    If data.GetFormat(vbCFText) Then
        commandText = data.GetData(vbCFText)
        If Left$(commandText, 16) <> "TRANSFER_browser" Then Exit Sub
         
        Call frm42SoundBrowser.extractDragCommand("jinglepalette", Index, "", -1, -1, commandText)
    ElseIf data.GetFormat(vbCFFiles) Then
        processAndDragnDropThisFileIntoJingles "jinglepalette", Index, data.Files(1)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "To Jingles drag drop: " & "  " & Err.Number)
End Sub


Private Sub btnAddJingle_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    dialogCalledFrom = "jinglepalette"
    dialogCalledFromIndex = -1  'just fore sure
    
    If dialogVisible = True Then
        frmDialogJinglePalette.ZOrder 0
    Else
        dialogJingleIndex = Index
        Call Dialog
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddJingle_Click:   " & Err.Number)
End Sub

Private Sub btnDeleteJingle_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If Len(jingleTitle(Index)) = 0 Then Exit Sub
    
    deletedJingleIndex = Index
    
    askQuestion sysCaptions_common_question(2) & vbNewLine & jingleTitle(Index), "deletejingle"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnDeleteJingle_Click:   " & Err.Number)
End Sub




Public Sub Dialog()
On Error GoTo ErrorHandler

    Dim X As Long, Y As Long, z As Long, W As Long, h As Long, i As Long
    Dim totchar As Long     '// How many characters
    Dim FilNam As Variant        '// must be variant or object to support for...each
    
    Dim fileString As String
    
    Set dsCmDlg = New ccrpFileDialogDLL
   
    Load frmDialogJinglePalette
    dialogVisible = True
   
    dsCmDlg.AddVBControl frmDialogJinglePalette.fraSoundDatas, 420, 0
    dsCmDlg.AddVBControl frmDialogJinglePalette.fraSoundButtons, 420, 188
   
    '// First, set the control's properties
    With dsCmDlg
        .ExtendedMode = 1 'chkExtendedMode.Value
        .FlatToolbar = 0 'chkFlatToolbar.Value
        '.HelpFile = "ccrpFD6.chm"
        .flags = .flags Or fdlgOFN_EXPLORER Or fdlgOFN_HELPBUTTON Or fdlgOFN_HIDEREADONLY Or fdlgOFN_ENABLESIZING
        '.Flags = .Flags Or fdlgOFN_EXPLORER Or fdlgOFN_ALLOWMULTISELECT Or fdlgOFN_HELPBUTTON Or fdlgOFN_HIDEREADONLY
        .Filter = "Hanganyagok|*.mp3;*.mp2;*.mp1;*.pcx;*.ogg;*.wav;*.aif;*.mo3;*.it;*.xm;*.s3m;*.mtm;*.mod;*.umx|Minden file|*.*"
        '.HelpCommand = fdlgHELP_INDEX
        '.HelpContext = 31
        .StartUpPosition = 2 '"centerScreen"
        .DialogLeft = 70
        .DialogTop = 40
        .CancelButtonCaption = sysCaptions_common_expression(43)
        .OkButtonCaption = "OK"
        
        If DirExists(defSoundBrowserPath) = True Then
            .InitDir = defSoundBrowserPath
        Else
            .InitDir = "C:\"
        End If
        
        .DialogWidth = 250
        
        .DialogTitle = "Hanganyag kiválasztása"
        
        '.hwndOwner = frmDialog.hwnd
        .ShowOpen
        'Debug.Print "3" & GetTickCount - lngStartTime
    End With
    
    If dsCmDlg.DialogCanceled Then
        frmDialogJinglePalette.Hide
        Set frmDialogJinglePalette = Nothing
        Exit Sub
    End If

    For Each FilNam In dsCmDlg.Filenames
        fileString = fileString + FilNam
    Next

   If fileString <> "" Then
        frmDialogJinglePalette.Hide
        Set frmDialogJinglePalette = Nothing
        Exit Sub
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Dialog: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Private Sub dsCmDlg_FileBrowse(ByVal sFileName As String)
On Error GoTo ErrorHandler

    Dim f As String

    f = UCase(Right(sFileName, 3))
    
    Select Case f
        Case "MP3", "MP2", "PCX", "WAV", "OGG"
            frmDialogJinglePalette.playFile = sFileName
            Call frmDialogJinglePalette.clearSoundInfos
            Call frmDialogJinglePalette.SoundInfo(sFileName)
            If frmDialogJinglePalette.isAuto = True Then Call frmDialogJinglePalette.SoundPlay(sFileName)
        Case Else
            Call frmDialogJinglePalette.clearSoundInfos
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dsCmDlg_FileBrowse: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Private Sub dsCmDlg_CancelDialog()
On Error GoTo ErrorHandler
    
   dialogVisible = False
   
   Unload frmDialogJinglePalette
   Set frmDialogJinglePalette = Nothing
   
   If (BASS_ChannelIsActive(dialogSoundhandle)) Then Call BASS_ChannelStop(dialogSoundhandle)
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dsCmDlg_CancelDialog: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Private Sub dsCmDlg_FileSelected(ByVal sFileName As String)
On Error GoTo ErrorHandler

    Dim selFile As String
    
    selFile = Replace(sFileName, ".umx", "")

    If BASS_ChannelIsActive(dialogSoundhandle) Then Call BASS_ChannelStop(dialogSoundhandle)
    
    If dialogCalledFrom = "jinglepalette" Then
        Call addThisJingleSoundToDatabase(selFile)
    End If
          
    dialogVisible = False

    Unload frmDialogJinglePalette
    Set frmDialogJinglePalette = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dialog fileSelected" & Err.Number & "  " & Err.Description & " " & Erl)
    Resume Next
End Sub


Private Sub offJingle(Index As Integer)
On Error GoTo ErrorHandler
    
    tmrJingles.Enabled = False
    tmrPause.Enabled = False
    
    If (BASS_ChannelIsActive(jingleHandle)) Then
        Call BASS_ChannelStop(jingleHandle)
        Call BASS_StreamFree(jingleHandle)
    End If
   
    PeakShowJingleClear
    
    btnJingleButton(Index).Tag = ""
    Call setProperJingleBackGround(Index, False)
    
    'btnJingleButton(Index).TextColor = vbWhite 'vbBlack 'getThisJingleForeColor(jingleFlag(Index))
    'btnJingleButton(Index).backColor = &H404040    '&HC0C0C0
    
    asxJingleButton(Index).Caption = " " & GetShortTime(jingleMSlength(Index) / 1000)
    asxJingleTime.Caption = ""
    Call setThisJingleTimeColor(jingleFlag(Index), Index)
 
    jingleStarted = 0

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "offJingle:   " & Err.Description & " " & Erl)
End Sub

Private Sub showPause(toEnable As Boolean)
On Error GoTo ErrorHandler
    
    If toEnable = True Then
        timeBeforePause = asxJingleTime.Caption
        pauseTime = 0
        LevelMeter1.Level = 0
        LevelMeter2.Level = 0
    End If
    
    tmrPause.Enabled = toEnable
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "showPause: " & Err.Number)
End Sub



Private Sub tmrPause_Timer()
On Error GoTo ErrorHandler
    
    pauseTime = pauseTime + 1
    
    Select Case pauseTime
        Case 1
            asxJingleTime.Caption = ""
            asxJingleButton(jingleStarted).Caption = ""
        Case 2
            asxJingleTime.Caption = timeBeforePause
            asxJingleButton(jingleStarted).Caption = timeBeforePause
        Case 3
            pauseTime = 0
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrPause_Timer: " & Err.Number)
End Sub

Private Sub tmrJingles_Timer(ByVal Milliseconds As Long)
On Error GoTo ErrorHandler
    
    Dim jinglePos As Double
    
    jinglePos = GetPlayingPos(jingleHandle)
    
    If jinglePos <> -1 Then
        asxJingleButton(jingleStarted).Caption = GetShortTime(jingleMSlength(jingleStarted) / 1000 - jinglePos)
        asxJingleTime.Caption = asxJingleButton(jingleStarted).Caption '"J" & Format(jingleStarted, "00") & " " &
        
        PeekshowJingle jingleHandle
    Else
        Call offJingle(jingleStarted)
    End If
    
Exit Sub
ErrorHandler:
    tmrJingles.Enabled = False
    Call ErrorLogWrite("ERR", "tmrJingles_Timer: " & Err.Number)
End Sub

' peek meter stuffs
Private Sub PeekshowJingle(handle As Long)
On Error GoTo ErrorHandler
        
    peekLevelJingles = BASS_ChannelGetLevel(handle)
    
    If peekLevelJingles = -1 Then peekLevelJingles = 0

    peekLevLeftJingles = LoWord(peekLevelJingles)
    peekLevRightJingles = HiWord(peekLevelJingles)
    
    LevelMeter1.Level = peekLevLeftJingles \ 327
    LevelMeter2.Level = peekLevRightJingles \ 327
    

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PeekshowJingle: " & Err.Description)
    Resume ExitFromSub
End Sub

Private Sub PeakShowJingleClear()
On Error GoTo ErrorHandler
    
    LevelMeter1.Level = 1
    LevelMeter2.Level = 1

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PeakShowJingleClear: " & Err.Description)
    Resume ExitFromSub
End Sub



Private Sub tmrAutoLoad_Timer(ByVal Milliseconds As Long)
On Error GoTo ErrorHandler

    Dim lastModified As String
    Static tempLastModified As String
    
    If sFileExist(defCommonDataPath & "jingles_updated.sav") = True Then
        lastModified = checkFileModifiedDate(defCommonDataPath & "jingles_updated.sav")
        If lastModified <> tempLastModified Then
            Call btnJingleGroup_Click(jingleOpenedGroup)
        End If
    End If

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "tmrAutoLoad_Timer: " & Err.Number)
End Sub

Private Sub resizeJinglePalette()
On Error GoTo ErrorHandler
    
    '********************************************************************************************************
    '*** JINGLE CART
    '********************************************************************************************************
    
    pctSpaceJingleCart.top = 0
    pctSpaceJingleCart.Width = Me.Width / Screen.TwipsPerPixelX
    pctSpaceJingleCart.Height = ((Me.Height / Screen.TwipsPerPixelY)) - 4
    
    
    'Exit Sub
    cntJingleCart_Settings.Left = pctSpaceJingleCart.Width - (cntJingleCart_Settings.Width + cntJingleCart_Peek.Width + 2)
    cntJingleCart_Peek.Left = pctSpaceJingleCart.Width - (cntJingleCart_Peek.Width + 2)
    
    cntJingleCart_Buttons.Width = pctSpaceJingleCart.Width - (cntJingleCart_Settings.Width + cntJingleCart_Peek.Width)
    
    'asxJingleTime.Width = cntJingleCart_Settings.Width - 14
    
    'Exit Sub
    
    cntJingleCart_Buttons.Height = pctSpaceJingleCart.Height
    cntJingleCart_Settings.Height = pctSpaceJingleCart.Height
    cntJingleCart_Peek.Height = pctSpaceJingleCart.Height
    LevelMeter1.Height = cntJingleCart_Peek.Height - 14
    LevelMeter2.Height = LevelMeter1.Height
    
    cntJingleCart_Buttons.top = 0
    cntJingleCart_Settings.top = 0
    cntJingleCart_Peek.top = 0
    
    setJingleView (jingleView)
    
    
    Dim i As Integer
    Dim jingleGroupWidth As Integer
    
    jingleGroupWidth = (asxJingleTime.Width / 5)
    
'    For I = 1 To 10
'        btnJingleGroup(I).Width = jingleGroupWidth - 4
'
'        Select Case I
'            Case 1
'                btnJingleGroup(I).Left = asxJingleTime.Left
'            Case 2, 3, 4, 5
'                btnJingleGroup(I).Left = ((I - 1) * jingleGroupWidth) + asxJingleTime.Left
'            Case 6
'                btnJingleGroup(I).Left = asxJingleTime.Left
'            Case 7, 8, 9, 10
'                btnJingleGroup(I).Left = ((I - 6) * jingleGroupWidth) + asxJingleTime.Left
'        End Select
'    Next I
    
    btnJingleView(0).top = cntJingleCart_Settings.Height - 33
    btnJingleView(1).top = btnJingleView(0).top
    btnJingleAutoLoad.top = btnJingleView(0).top
    
    fraMainProgressbar.Left = ((Me.Width - cntJingleCart_Settings.Width) / (2 * Screen.TwipsPerPixelX)) - fraMainProgressbar.Width / 2
    fraMainProgressbar.top = (Me.Height / (2 * Screen.TwipsPerPixelY)) - fraMainProgressbar.Height / 2
    
    pctSpaceJingleCart.Visible = True

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "resizeJinglePalette: " & Err.Number)
End Sub

Public Sub setJingleView(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim jingleWidth As Long
    Dim jingleHeight As Long

    Select Case jingleView
        Case 0
            jingleWidth = cntJingleCart_Buttons.Width / 2
            jingleHeight = cntJingleCart_Buttons.Height / 10
            
            For i = 1 To 20
                btnJingleButton(i).Visible = False
            Next i
            DoEvents
            
            For i = 1 To 20
                btnJingleButton(i).Width = jingleWidth
                btnJingleButton(i).Height = jingleHeight
                Call scalePicture(btnJingleButton(i))
    
                If i < 11 Then
                    btnJingleButton(i).Left = 0
                    btnJingleButton(i).top = jingleHeight * (i - 1)
                Else
                    btnJingleButton(i).Left = jingleWidth
                    btnJingleButton(i).top = jingleHeight * (i - 11)
                End If
                
                asxJingleButton(i).Left = btnJingleButton(i).Width - (asxJingleButton(i).Width + 10)
                asxJingleButton(i).ZOrder 0
                
                asxJingleButton(i).Width = 75
                asxJingleButton(i).Height = 24
                
                asxJingleButton(i).top = btnJingleButton(i).Height - asxJingleButton(i).Height - 10
                
                btnDeleteJingle(i).Left = asxJingleButton(i).Left - btnDeleteJingle(i).Width - 4
                btnAddJingle(i).Left = btnDeleteJingle(i).Left - btnAddJingle(i).Width - 4
                
                btnDeleteJingle(i).top = asxJingleButton(i).top
                btnAddJingle(i).top = asxJingleButton(i).top
                
                btnDeleteJingle(i).Height = 30
                btnAddJingle(i).Height = 30
               
                lblJingleButton(i).top = btnJingleButton(i).Height / 2 - lblJingleButton(i).Height / 2 + 10
                lblJingleButton(i).Left = 10
                lblJingleButton(i).Width = btnJingleButton(i).Width - 20
                'lblJingleButton(I).Caption = "btnJingleButton"
            Next i
            
            For i = 1 To 20
                btnJingleButton(i).Visible = True
            Next i
        Case 1
            jingleWidth = cntJingleCart_Buttons.Width / 4
            jingleHeight = cntJingleCart_Buttons.Height / 5
            
            For i = 1 To 20
                btnJingleButton(i).Visible = False
            Next i
            DoEvents
            
            For i = 1 To 20
                
                btnJingleButton(i).Width = jingleWidth
                btnJingleButton(i).Height = jingleHeight
                Call scalePicture(btnJingleButton(i))
                
                Select Case i
                    Case 1, 2, 3, 4, 5
                        btnJingleButton(i).Left = 0
                        btnJingleButton(i).top = jingleHeight * (i - 1)
                    Case 6, 7, 8, 9, 10
                        btnJingleButton(i).Left = jingleWidth
                        btnJingleButton(i).top = jingleHeight * (i - 6)
                    Case 11, 12, 13, 14, 15
                        btnJingleButton(i).Left = jingleWidth * 2
                        btnJingleButton(i).top = jingleHeight * (i - 11)
                    Case 16, 17, 18, 19, 20
                        btnJingleButton(i).Left = jingleWidth * 3
                        btnJingleButton(i).top = jingleHeight * (i - 16)
                End Select
                
                asxJingleButton(i).Left = btnJingleButton(i).Width - (asxJingleButton(i).Width + 10)
                asxJingleButton(i).ZOrder 0
                
                asxJingleButton(i).Width = 75
                asxJingleButton(i).Height = 24
                
                asxJingleButton(i).top = btnJingleButton(i).Height - (2 * btnDeleteJingle(i).Height) - 4
                
                btnDeleteJingle(i).Left = asxJingleButton(i).Left + 4
                btnAddJingle(i).Left = btnDeleteJingle(i).Left + btnDeleteJingle(i).Width + 8
                
                btnDeleteJingle(i).top = btnJingleButton(i).Height - (btnDeleteJingle(i).Height) - 4
                btnAddJingle(i).top = btnDeleteJingle(i).top
                
                btnDeleteJingle(i).Height = 30
                btnAddJingle(i).Height = 30
                
                lblJingleButton(i).top = btnJingleButton(i).Height / 2 - lblJingleButton(i).Height / 2 + 10
                lblJingleButton(i).Left = 10
                lblJingleButton(i).Width = btnJingleButton(i).Width - 20
                'lblJingleButton(I).Caption = "btnJingleButton"
            Next i
            
            For i = 1 To 20
                btnJingleButton(i).Visible = True
            Next i
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setJingleView: " & Err.Description & " " & Erl)
End Sub

Public Sub setJingleLook()
On Error GoTo ErrorHandler
   
    Dim i As Integer
    
    For i = 1 To 20
        lblJingleButton(i).Font.Size = 16
        lblJingleButton(i).ForeColor = vbWhite
        lblJingleButton(i).BackStyle = 0
        lblJingleButton(i).Visible = True
        
        btnJingleButton(i).backColor = vbBlack
    Next i
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setJingleLook: " & Err.Description & " " & Erl)
End Sub

Private Sub loadButtonPictures()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    For i = 1 To 20
        Set btnAddJingle(i).Picture = Me.imlJinglesMiniButtons.ListImages(1).Picture
        Set btnDeleteJingle(i).Picture = Me.imlJinglesMiniButtons.ListImages(3).Picture
        Set asxJingleButton(i).Picture = Me.imlJinglesMiniButtons.ListImages(7).Picture
    Next i
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "loadButtonPictures: " & Err.Description & " " & Erl)
End Sub

Public Sub setThisJingleTimeColor(flagItem As String, jingleIndex As Integer)
On Error GoTo ErrorHandler
    
'    With asxJingleButton(jingleIndex)
'        Select Case flagItem
'            Case "D"
'                '.ForeColor = vbWhite
'                .backColor = vbRed
'            Case "M"
'                '.ForeColor = vbWhite
'                .backColor = vbBlue
'            Case "S"
'                '.ForeColor = vbBlack
'                .backColor = vbYellow
'            Case "V"
'                '.ForeColor = vbBlack
'                .backColor = vbGreen
'            Case "N"
'                '.ForeColor = vbBlack
'                .backColor = vbGreen
'        End Select
'    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setThisJingleTimeColor:   " & Err.Number)
End Sub

Public Sub clearJingles()
On Error GoTo ErrorHandler

    Dim j As Integer
    
    With Me
        For j = 1 To 20
            '.btnJingleButton(J).Appearance = .backColor = &H404040
            .lblJingleButton(j).Caption = ""
            
            .asxJingleButton(j).Caption = ""
            '.asxJingleButton(J).backColor = &H808080
            '.asxJingleButton(j).ForeColor = vbWhite
            .asxJingleButton(j).Tag = 0
        Next j
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "clearJingles:   " & Err.Number)
End Sub

Public Sub openDynamicJingles()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim selPath As String
    Dim selFlag As String
    
    Dim selFile As String
    Dim jCount As String
    
    With Me
        For i = 1 To 20
            jCount = Format(i, "00")
            
            selPath = sReadINI("Jingles", "Pat" & jCount, INIFileName)
            selFlag = sReadINI("Jingles", "Fla" & jCount, INIFileName)
            selFile = getTotalPathBySoundPath(selFlag, selPath)
            
            'Debug.Print i & " " & selFlag & " " & selPath & " " & selFile
            If Len(selPath) > 0 And sFileExist(selFile) = True Then
                jingleFlag(i) = sReadINI("Jingles", "Fla" & jCount, INIFileName)
                jingleTitle(i) = Replace(sReadINI("Jingles", "Tit" & jCount, INIFileName), "chr(39)", "'")
                jinglePath(i) = sReadINI("Jingles", "Pat" & jCount, INIFileName)
                jingleMSlength(i) = checkLongNumeric(sReadINI("Jingles", "Len" & jCount, INIFileName))
                jingleVolume(i) = checkNumeric(sReadINI("Jingles", "Vol" & jCount, INIFileName))
                jingleID(i) = checkNumeric(sReadINI("Jingles", "ID" & jCount, INIFileName))
                
                '.btnJingleButton(i).backColor = &H404040 '&HC0C0C0
                '.btnJingleButton(i).TextColor = vbWhite  'vbBlack
                
                '.btnJingleButton(i).backColor = &HC0C0C0
                '.btnJingleButton(i).TextColor = vbBlack ' getThisJingleForeColor(jingleFlag(I))
                
                If i < 13 Then
                    .lblJingleButton(i).Caption = " (F" & i & ") " & Left$(jingleTitle(i), 30)
                Else
                    .lblJingleButton(i).Caption = " " & Left$(jingleTitle(i), 30)
                End If
                '.btnJingleButton(i).Caption = "   " & jingleTitle(i)
                
                Call setThisJingleTimeColor(jingleFlag(i), i)
                
                If jingleMSlength(i) > 0 Then .asxJingleButton(i).Caption = " " & GetShortTime(jingleMSlength(i) / 1000)
            Else
                '.btnJingleButton(i).backColor = &H404040
                .asxJingleButton(i).backColor = &H808080
            End If
        Next i
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openDynamicJingles: " & Err.Description)
End Sub

Public Sub openJingleBankTitles(radioID As Integer)
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim selGroup As Integer
    
    ' check frm42NETDatabase.conSQLStructures ' old dbPlayerDatabase
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & defTblJinglePalette & " WHERE " & defJinglePaletteOwnRadio & " = " & radioID & " ORDER BY " & defJinglePalette & " ASC", frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
   
    If Not rs.EOF Then rs.MoveFirst
    
    With Me
        Do While Not rs.EOF
            selGroup = rs(defJinglePalette)
            If selGroup = 1 Then
                .btnJingleGroup(selGroup).ToolTipText = Trim(Format(rs(defJinglePaletteBankTitle)))
                'Debug.Print rs(defJinglePaletteBankTitle)
            End If
            rs.MoveNext
        Loop
    End With
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openJingleBankTitles: " & Err.Description)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

Public Sub openJingles(ByVal radioID As Integer, paletteGroup As Integer)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    Dim i As Integer
    Dim selMSlength As Long
    Dim selFile As String
    
    ' check frm42NETDatabase.conSQLStructures ' old dbPlayerDatabase
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    If radioID = 0 Then radioID = 1
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & defTblJinglePalette & " WHERE " & defJinglePaletteOwnRadio & " = " & radioID & " AND " & defJinglePalette & " = " & paletteGroup & " ORDER BY " & defJinglePaletteOrder & " ASC", frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
   
    If Not rs.EOF Then rs.MoveFirst
    
    With Me
        Do While Not rs.EOF
            i = rs(defJinglePaletteOrder)
            
            jingleFlag(i) = rs(defJinglePaletteFlag)
            jingleTitle(i) = Replace(rs(defJinglePaletteTitle), "chr(39)", "'")
            jinglePath(i) = rs(defJinglePalettePath)
            selMSlength = rs(defJinglePaletteMSLength)
            jingleMSlength(i) = selMSlength
            jingleVolume(i) = SetVolume(rs(defJinglePaletteVolume))
            jingleID(i) = rs(defJinglePaletteSoundID)
            
            'Debug.Print I & " " & jingleTitle(I) & " " & selMSlength
            
            If Len(jingleFlag(i)) > 0 Then
                selFile = getTotalPathBySoundPath(jingleFlag(i), jinglePath(i))
                
                If sFileExist(selFile) = True Then
                    If i < 13 Then
                        .lblJingleButton(i).Caption = " (F" & i & ") " & Left$(jingleTitle(i), 30)
                    Else
                        .lblJingleButton(i).Caption = " " & Left$(jingleTitle(i), 30)
                    End If
                    '.btnJingleButton(i).backColor = &H404040 '&HC0C0C0
                    '.btnJingleButton(i).TextColor = vbWhite 'vbBlack
                  
                    .asxJingleButton(i).Caption = " " & GetShortTime(selMSlength / 1000)    ' displayed length
                    Call setThisJingleTimeColor(jingleFlag(i), i)
                Else
                    '.btnJingleButton(i).Caption = "hiányzik: " & jingleTitle(i)
                End If
            Else
                
            End If
            
            rs.MoveNext
        Loop
    End With
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openJingles: " & Err.Description)
    Set rs = Nothing
    CloseConnection "structure", False
End Sub

Public Sub addThisJingleSoundToDatabase(selFile As String)
On Error GoTo ErrorHandler

    Dim lRow As Long
    Dim soundRows As Long
    
    Dim thisLength As Long
    Dim thisFlag As String
    Dim thisID As Long
    Dim thisTitle As String
    Dim thisGroup As Long
    
    Dim sourceFile As String
    Dim targetFile As String
    
    Dim selSoundInfo As String
    
    Dim radioID As Long
    
    jingleIsCopiing = True
         
    thisLength = GetSoundMSLength(selFile)
    
    thisTitle = ExtractFileName(selFile)
    thisTitle = Trim$(Left$(thisTitle, Len(thisTitle) - 4))
    
    thisFlag = jingleSetAsFlag
    
    'Debug.Print "dialogJingleIndex: " & dialogJingleIndex
    'Debug.Print "caption before1: " & lblJingleButton(dialogJingleIndex).Caption & " " & lblJingleButton(dialogJingleIndex).Visible

  
    'If Me.cboJingleSetAsGroup.ListIndex = -1 Then thisFlag = jingleSetAsFlag 'Me.cboJingleSetAsGroup.ListIndex = 0
     'cboJingleSetAsGroup.ItemData(cboJingleSetAsGroup.ListIndex)
    
    If defSurferJinglesImportInto = "S" Then
        thisGroup = defSurferJinglesImportCategory_Jingles
    Else
        thisGroup = defSurferJinglesImportCategory_Voices
    End If
    
    selSoundInfo = GetInfosWithAttention_Short_Universal(-1, selFile)
    
    DoEvents
     
    If thisFlag = "S" Then
        thisID = AddNewSound_OtherSound(selSoundInfo, "S", "", thisTitle, "", thisLength, 0, _
                                        0, 0, 0, 0, 0, 0, "", thisGroup, "", CLng(metaDataRadioOwnerIsMain), "Jingle paletta dragndrop")
        Call WriteDatabaseUpdated("jingles")
    Else
        thisID = AddNewSound_OtherSound(selSoundInfo, "V", "", thisTitle, "", thisLength, 0, _
                                        0, 0, 0, 0, 0, 0, "", thisGroup, "", CLng(metaDataRadioOwnerIsMain), "Jingle paletta dragndrop")
        Call WriteDatabaseUpdated("voices")
    End If
    
    
    If thisID > 0 Then
        
        sourceFile = selFile
        targetFile = GetTotalPath(thisFlag, thisID)
        
        Me.fraMainProgressbar.Visible = True
        Debug.Print "fraMainProgressbar is visible: " & Me.fraMainProgressbar.Visible
        
        Me.fraMainProgressbar.ZOrder 0
        DoEvents
        
        Debug.Print "fraMainProgressbar is visible: " & Me.fraMainProgressbar.Visible
        
        Call CopyFast(sourceFile, targetFile, Me.pgbMainProgressBar)
        'Call CreateWaveFormPeakFile(targetFile, frm42SoundBrowser.pgbMainProgressBar)
        
        
        
        jingleTitle(dialogJingleIndex) = thisTitle
        jinglePath(dialogJingleIndex) = get42SoundPath(thisFlag, thisID)
        jingleMSlength(dialogJingleIndex) = thisLength
        jingleVolume(dialogJingleIndex) = 50
        jingleInitialVolume(dialogJingleIndex) = 0
        jingleFlag(dialogJingleIndex) = thisFlag
        jingleID(dialogJingleIndex) = thisID

        If dialogJingleIndex < 13 Then
           lblJingleButton(dialogJingleIndex).Caption = " (F" & dialogJingleIndex & ") " & Left$(jingleTitle(dialogJingleIndex), 30)
        Else
           lblJingleButton(dialogJingleIndex).Caption = " " & Left$(jingleTitle(dialogJingleIndex), 30)
        End If
        
        asxJingleButton(dialogJingleIndex).Caption = " " & GetShortTime(jingleMSlength(dialogJingleIndex) / 1000)    ' displayed length
        Call setThisJingleTimeColor("", dialogJingleIndex)
          
        lblJingleButton(dialogJingleIndex).Visible = True
        asxJingleButton(dialogJingleIndex).Visible = True
          
        radioID = metaDataRadioOwnerIsMain
        If radioID = 0 Then radioID = 1
        
        
         
        If jingleOpenedGroup < 10 Then
            Call saveJingle(radioID, jingleOpenedGroup, dialogJingleIndex)
        Else
            Call saveDynamicJingle(dialogJingleIndex)
        End If
        
        Debug.Print "caption before2: " & lblJingleButton(dialogJingleIndex).Caption & " " & lblJingleButton(dialogJingleIndex).Visible
        lblJingleButton(dialogJingleIndex).ZOrder 0
        lblJingleButton(dialogJingleIndex).Refresh
        
        'Call btnJingleGroup_Click(jingleOpenedGroup)
        
    End If
    
    Debug.Print "caption after: " & lblJingleButton(dialogJingleIndex).Caption & " " & lblJingleButton(dialogJingleIndex).Visible
    Debug.Print "dialogJingleIndex: " & dialogJingleIndex
    
    'break
    jingleIsCopiing = False
    
    fraMainProgressbar.Visible = False
 
Exit Sub
ErrorHandler:
    jingleIsCopiing = False
    Call ErrorLogWrite("ERR", "addThisJingleSoundToDatabase: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub tmrAdmin_Timer()
On Error GoTo ErrorHandler
'
'    If dialogJingleIndex = 0 Then dialogJingleIndex = 1
'    asxJingleTime.Visible = True
'    asxJingleTime.Caption = lblJingleButton(dialogJingleIndex).Caption
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrAdmin_Timer: " & Err.Number)
End Sub

Private Sub displayDragnDropedFile(Index As Integer, selMSlength As Long)
On Error GoTo ErrorHandler
      
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "displayDragnDropedFile: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub deleteThisJingleFromPalette(Index As Integer)
On Error GoTo ErrorHandler
    
    jingleFlag(Index) = ""
    jingleTitle(Index) = ""
    jinglePath(Index) = ""
    jingleMSlength(Index) = 0
    jingleVolume(Index) = 0
    jingleInitialVolume(Index) = 0
    jingleID(Index) = 0
    
    lblJingleButton(Index).Caption = ""
    asxJingleButton(Index).Caption = ""
    
    If jingleOpenedGroup < 10 Then
        Call saveJingle(metaDataRadioOwnerIsMain, jingleOpenedGroup, Index)
    Else
        Call saveDynamicJingle(Index)
    End If
    
    lblJingleButton(Index).Caption = ""
    asxJingleButton(Index).Caption = ""
    
    DoEvents
        
    Call btnJingleGroup_Click(jingleOpenedGroup)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteThisJingleFromPalette: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Function signalAddNewSignalToTheGroup(signalID As Long, groupID As Long, title As String, notice As String) As Long
On Error GoTo ErrorHandler
    
    executeQuery_SQL "structure", "UPDATE " & defTblJingle & " SET " & def_00_JingleGroup & " = " & groupID & " WHERE " & def_00_ID & " = " & signalID
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "signalAddNewSignalToTheGroup: " & Err.Number & "  " & Err.Description)
End Function

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
    
        Case vbKeyF1
             
            Call btnJingleButton_Click(1)
            'Call cmdJingles_Click(1)
        Case vbKeyF2
             
            Call btnJingleButton_Click(2)
        Case vbKeyF3
             
            Call btnJingleButton_Click(3)
        Case vbKeyF4
             
            Call btnJingleButton_Click(4)
        Case vbKeyF5
             
            Call btnJingleButton_Click(5)
        Case vbKeyF6
             
            Call btnJingleButton_Click(6)
        Case vbKeyF7
             
            Call btnJingleButton_Click(7)
        Case vbKeyF8
             
            Call btnJingleButton_Click(8)
        Case vbKeyF9
             
            Call btnJingleButton_Click(9)
        Case vbKeyF10
             
            Call btnJingleButton_Click(10)
        Case vbKeyF11
             
            Call btnJingleButton_Click(11)
        Case vbKeyF12
             
            Call btnJingleButton_Click(12)
    End Select
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "jingle palette Form_KeyDown: " & Err.Number)
End Sub


Private Sub Form_Resize()
On Error GoTo ErrorHandler
    
    If jinglesAppLoaded = False Then Exit Sub
    resizeJinglePalette
        
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Form_Resize: " & Err.Number)
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrorHandler

    tmrJingles.Enabled = False
    tmrAutoLoad.Enabled = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_Unload: " & Err.Number)
End Sub

Private Sub setProperJingleBackGround(Index As Integer, toSwitchOn As Boolean)
On Error GoTo ErrorHandler
    
    If jingleView = 0 Then
        If toSwitchOn = True Then
            Set btnJingleButton(Index).Picture = Me.imlJinglesBackground.ListImages(3).Picture
        Else
            Set btnJingleButton(Index).Picture = Me.imlJinglesBackground.ListImages(1).Picture
        End If
    Else
        If toSwitchOn = True Then
            Set btnJingleButton(Index).Picture = Me.imlJinglesBackground.ListImages(4).Picture
        Else
            Set btnJingleButton(Index).Picture = Me.imlJinglesBackground.ListImages(2).Picture
        End If
    End If
    
    Call scalePicture(btnJingleButton(Index))
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setProperJingleBackGround: " & Err.Number)
End Sub

Private Sub createJingleElements()
    On Error GoTo ErrorHandler
'
          Dim i As Integer
          
            'btnJingleButton(I).Visible = True
'
'20        If btnJingleButton.UBound > 0 Then Exit Sub
'
30        For i = 1 To 20
            btnJingleButton(i).Visible = True
            btnJingleButton(i).ScaleMode = 3
            btnJingleButton(i).OLEDropMode = 1
            
            btnDeleteJingle(i).Visible = True
            btnAddJingle(i).Visible = True
            
            lblJingleButton(i).OLEDropMode = 1
                
            
            
            'asxJingleTime(I).Width = 75
            'asxJingleTime(I).Height = 24
            
            'Set asxJingleTime(I).Picture = Me.imlGroupButtons.ListImages(31).Picture
            
'40            Load btnJingleButton(I)
'50            Set btnJingleButton(I).Container = cntJingleCart_Buttons
60
'
'70            Load lblJingleButton(I)
'80            Set lblJingleButton(I).Container = btnJingleButton
'90            lblJingleButton(I).Visible = True
'
'100           Load btnAddJingle(I)
'110           Set btnAddJingle(I).Container = btnJingleButton
'120           btnAddJingle(I).Visible = True
'
'130           Load btnDeleteJingle(I)
'140           Set btnDeleteJingle(I).Container = btnJingleButton
'150           btnDeleteJingle(I).Visible = True
160       Next i
          
170   Exit Sub
ErrorHandler:
180       Call ErrorLogWrite("ERR", "createJingleElements: " & Err.Description & " " & Erl)
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler

    If jinglesAppLoaded = True Then Exit Sub
    jinglesAppLoaded = True
    
    ' jingles related
    lblSelectedRadio.Caption = getThisRadio(metaDataRadioOwnerIsMain)
    defPlaylistFileName = getThisRadio(metaDataRadioOwnerIsMain)
    
    createJingleElements
    
    '*************************************************************************************************************
    '*** JINGLE PALETTE
    '*************************************************************************************************************
    If adminModeSoundBrowser = "normal" Or adminModeSoundBrowser = "jinglepalette" Then
        Call setJingleLook
        Call btnJingleView_Click(0)
        loadButtonPictures
        
        'Call btnSelect_Click(1)
        Call openJingleBankTitles(thisRadioID)
        Call btnJingleGroup_Click(1)
        Call btnJingleSetAs_Click(0)    ' set as jingle
        
        'If adminModeSoundBrowser = "jinglepalette" Then btnSelect_Click (1)
    End If
    
    setPausedModeLayout
    
'    Debug.Print "defSurferJinglesImportInto: " & defSurferJinglesImportInto
'    Debug.Print "defSurferJinglesImportCategory_Jingles: " & defSurferJinglesImportCategory_Jingles
'    Debug.Print "defSurferJinglesImportCategory_Voices: " & defSurferJinglesImportCategory_Voices
'
    If defSurferJinglesImportInto = "S" Then
        btnJingleSetAs_Click (0)
    Else
        btnJingleSetAs_Click (1)
    End If
    
    If Me.cboJingleSetAsGroup.ListIndex - 1 Then cboJingleSetAsGroup.ListIndex = 0

    
    Set tmrJingles = New ccrpTimer
    With tmrJingles
        .EventType = TimerPeriodic: .Interval = 100: .Enabled = False: .Stats.Frequency = 20 'Set .Notify = Me
    End With
    
    Set tmrAutoLoad = New ccrpTimer
    With tmrAutoLoad
        .EventType = TimerPeriodic: .Interval = 10000: .Enabled = False: .Stats.Frequency = 20 'Set .Notify = Me
    End With
    
    formLoaded = True
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "tmrAutoLoad_Timer: " & Err.Number)
End Sub
