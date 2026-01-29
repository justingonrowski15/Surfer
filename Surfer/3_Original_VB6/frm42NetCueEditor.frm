VERSION 5.00
Object = "{6F714D43-E4EF-11D4-93EF-00D0D7032099}#7.1#0"; "amp3dj.ocx"
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Object = "{3E2E5A60-5763-11D5-A29B-F938E4C62136}#10.5#0"; "levelm.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{C30897B9-75AC-11D2-94E3-000000000000}#1.4#0"; "ARButton.ocx"
Begin VB.Form frm42NetCueEditor 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "CueEditor"
   ClientHeight    =   4455
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15090
   ControlBox      =   0   'False
   Icon            =   "frm42NetCueEditor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   ScaleHeight     =   297
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1006
   Begin AMP3DJLib.Amp3dj Amp3Cue 
      Height          =   720
      Left            =   14040
      TabIndex        =   54
      Top             =   1320
      Width           =   720
      _Version        =   458753
      _ExtentX        =   1270
      _ExtentY        =   1270
      _StockProps     =   0
      UserData        =   0.1
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3255
      Left            =   14040
      Picture         =   "frm42NetCueEditor.frx":164A
      ScaleHeight     =   3255
      ScaleWidth      =   195
      TabIndex        =   53
      Top             =   120
      Width           =   195
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   14040
      Top             =   2040
   End
   Begin VB.PictureBox pctSpaceLoop 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00847B73&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   4500
      Left            =   0
      ScaleHeight     =   300
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   859
      TabIndex        =   0
      Top             =   0
      Width           =   12885
      Begin VB.PictureBox PictureLoop 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   3135
         Left            =   120
         OLEDropMode     =   1  'Manual
         ScaleHeight     =   209
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   625
         TabIndex        =   58
         Top             =   390
         Width           =   9375
         Begin VB.PictureBox pctMoveElement 
            Height          =   1575
            Left            =   3480
            ScaleHeight     =   101
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   149
            TabIndex        =   77
            Top             =   720
            Visible         =   0   'False
            Width           =   2295
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   59
            Top             =   0
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   65280
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "START"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
         End
         Begin CCRProgressBar6.ccrpProgressBar pgbLoadingLoop 
            Height          =   255
            Left            =   2520
            Top             =   1200
            Visible         =   0   'False
            Width           =   3855
            _ExtentX        =   6800
            _ExtentY        =   450
            AutoCaption     =   1
            Caption         =   "0%"
            FillColor       =   255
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
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   6
            Left            =   4560
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16711935
            HighlightColor  =   16711935
            ShadowColor     =   16711935
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   7
            Left            =   5160
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16576
            HighlightColor  =   16576
            ShadowColor     =   16576
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   0
            Left            =   0
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   12648384
            HighlightColor  =   12648384
            ShadowColor     =   12648384
         End
         Begin AIFCmp1.asxBars asxCursor 
            Height          =   3060
            Left            =   7800
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16777215
            HighlightColor  =   16777215
            ShadowColor     =   16777215
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   2
            Left            =   1320
            Top             =   0
            Visible         =   0   'False
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   8421631
            HighlightColor  =   8421631
            ShadowColor     =   8421631
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   3
            Left            =   1920
            Top             =   0
            Visible         =   0   'False
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   8421631
            HighlightColor  =   8421631
            ShadowColor     =   8421631
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   1
            Left            =   600
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            ShadowColor     =   14737632
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   4
            Left            =   2640
            Top             =   0
            Visible         =   0   'False
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16711680
            HighlightColor  =   16711680
            ShadowColor     =   16711680
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   5
            Left            =   3120
            Top             =   0
            Visible         =   0   'False
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16711680
            HighlightColor  =   16711680
            ShadowColor     =   16711680
         End
         Begin AIFCmp1.asxBars asxLoop 
            Height          =   3060
            Index           =   8
            Left            =   6000
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16744576
            HighlightColor  =   16744576
            ShadowColor     =   16744576
         End
         Begin AIFCmp1.asxBars asxPosition 
            Height          =   3060
            Left            =   960
            Top             =   0
            Width           =   30
            _ExtentX        =   53
            _ExtentY        =   5398
            Orientation     =   1
            BackColor       =   16776960
            HighlightColor  =   16776960
            ShadowColor     =   16776960
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   1
            Left            =   120
            TabIndex        =   60
            Top             =   240
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   65535
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "INTRO"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   2
            Left            =   120
            TabIndex        =   61
            Top             =   480
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "LOOP1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   3
            Left            =   120
            TabIndex        =   62
            Top             =   720
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   " LOOP2"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   4
            Left            =   120
            TabIndex        =   63
            Top             =   960
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16711680
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "TEA1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   5
            Left            =   120
            TabIndex        =   64
            Top             =   1200
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16711680
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "TEA2"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   6
            Left            =   120
            TabIndex        =   65
            Top             =   1740
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16711935
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "NEXT"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   7
            Left            =   120
            TabIndex        =   66
            Top             =   1980
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16576
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "FOUT"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoop 
            Height          =   210
            Index           =   8
            Left            =   120
            TabIndex        =   67
            Top             =   2220
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16744576
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "END"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   0
            Left            =   720
            TabIndex        =   68
            Top             =   0
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   1
            Left            =   720
            TabIndex        =   69
            Top             =   240
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   2
            Left            =   720
            TabIndex        =   70
            Top             =   480
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   3
            Left            =   720
            TabIndex        =   71
            Top             =   720
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   4
            Left            =   720
            TabIndex        =   72
            Top             =   960
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   5
            Left            =   720
            TabIndex        =   73
            Top             =   1200
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   6
            Left            =   720
            TabIndex        =   74
            Top             =   1740
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   7
            Left            =   720
            TabIndex        =   75
            Top             =   1980
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
         Begin AIFCmp1.asxPowerButton lblLoopPlay 
            Height          =   210
            Index           =   8
            Left            =   720
            TabIndex        =   76
            Top             =   2220
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   370
            FocusStyle      =   2
            BackColor       =   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MaskColor       =   16777215
            SystemGraphic   =   12
            TextColor       =   0
         End
      End
      Begin VB.PictureBox pctPowerIntroHolder 
         Appearance      =   0  'Flat
         BackColor       =   &H00404040&
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         ForeColor       =   &H80000008&
         Height          =   510
         Left            =   120
         ScaleHeight     =   34
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   612
         TabIndex        =   49
         Top             =   2970
         Visible         =   0   'False
         Width           =   9180
         Begin VB.PictureBox fraPowerIntro 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            FillColor       =   &H000080FF&
            FillStyle       =   2  'Horizontal Line
            ForeColor       =   &H80000008&
            Height          =   450
            Left            =   4440
            ScaleHeight     =   28
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   79
            TabIndex        =   50
            Top             =   30
            Width           =   1215
         End
         Begin VB.Label lblPowerIntroInfo 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   390
            Left            =   5760
            TabIndex        =   51
            Top             =   60
            Width           =   3255
         End
      End
      Begin VB.PictureBox pctHorizontalScroll 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   180
         Left            =   120
         ScaleHeight     =   180
         ScaleWidth      =   9180
         TabIndex        =   34
         Top             =   3510
         Width           =   9180
         Begin VB.PictureBox pctBottomKnob 
            Appearance      =   0  'Flat
            BackColor       =   &H000080FF&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   150
            Left            =   4560
            ScaleHeight     =   150
            ScaleWidth      =   255
            TabIndex        =   38
            Top             =   10
            Width           =   255
         End
         Begin VB.Label asxViewInformation 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   4920
            TabIndex        =   43
            Top             =   0
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin VB.PictureBox pctTop 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   120
         ScaleHeight     =   16
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   612
         TabIndex        =   31
         Top             =   120
         Width           =   9180
         Begin VB.PictureBox pctCursor 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   4800
            Picture         =   "frm42NetCueEditor.frx":2030
            ScaleHeight     =   17
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   16
            TabIndex        =   32
            Top             =   0
            Width           =   240
         End
         Begin VB.Label asxCursorInformation 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   210
            Left            =   5280
            TabIndex        =   33
            Top             =   30
            Width           =   2175
         End
      End
      Begin VB.Frame fraMask 
         Appearance      =   0  'Flat
         BackColor       =   &H00847B73&
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         ForeColor       =   &H80000008&
         Height          =   4440
         Left            =   9840
         TabIndex        =   1
         Top             =   0
         Width           =   2970
         Begin AIFCmp1.asxPowerButton CommandOK_Browser 
            Height          =   375
            Left            =   480
            TabIndex        =   55
            Top             =   3960
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   33023
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "MÛSORBA"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin VB.PictureBox pctPeekHolder 
            BackColor       =   &H00808080&
            BorderStyle     =   0  'None
            Height          =   3960
            Left            =   0
            ScaleHeight     =   264
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   26
            TabIndex        =   52
            Top             =   140
            Width           =   390
            Begin levelm.LevelMeter LevelMeter2 
               Height          =   3900
               Left            =   210
               Top             =   0
               Width           =   135
               _ExtentX        =   238
               _ExtentY        =   6879
               Level           =   1
               ShowPeak        =   0   'False
               MidColor        =   65280
               HiLevel         =   94
               MidLevel        =   87
               Border          =   0   'False
               Horizontal      =   0   'False
               Reverse         =   0   'False
               PeakDelay       =   500
               Gradient        =   -1  'True
               Solid           =   0   'False
            End
            Begin levelm.LevelMeter LevelMeter1 
               Height          =   3900
               Left            =   45
               Top             =   0
               Width           =   135
               _ExtentX        =   238
               _ExtentY        =   6879
               Level           =   1
               ShowPeak        =   0   'False
               MidColor        =   65280
               HiLevel         =   94
               MidLevel        =   87
               Border          =   0   'False
               Horizontal      =   0   'False
               Reverse         =   0   'False
               PeakDelay       =   500
               Gradient        =   -1  'True
               Solid           =   0   'False
            End
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   8
            Left            =   1050
            Top             =   2160
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   60
            Left            =   465
            Top             =   2670
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   4210752
            Caption         =   "track"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxCursorPosition 
            Height          =   255
            Index           =   0
            Left            =   1050
            Top             =   2670
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   2
            Left            =   2205
            TabIndex        =   2
            Top             =   630
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   2
            Left            =   465
            Top             =   630
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   255
            Caption         =   "loop1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   2
            Left            =   1050
            Top             =   630
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   3
            Left            =   465
            Top             =   885
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   255
            Caption         =   "loop2"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   3
            Left            =   1050
            Top             =   885
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   2
            Left            =   1950
            TabIndex        =   3
            Top             =   630
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   3
            Left            =   2205
            TabIndex        =   4
            Top             =   885
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   3
            Left            =   1950
            TabIndex        =   5
            Top             =   885
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   1
            Left            =   2205
            TabIndex        =   6
            Top             =   375
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   1
            Left            =   465
            Top             =   375
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   65535
            Caption         =   "intro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   1
            Left            =   1050
            Top             =   375
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   1
            Left            =   1950
            TabIndex        =   7
            Top             =   375
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   0
            Left            =   2205
            TabIndex        =   8
            Top             =   120
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483642
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   0
            Left            =   465
            Top             =   120
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   65280
            HighlightDkColor=   -2147483628
            Caption         =   "start"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   0
            Left            =   1050
            Top             =   120
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            HighlightDkColor=   -2147483628
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   0
            Left            =   1950
            TabIndex        =   9
            Top             =   120
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   6
            Left            =   1050
            Top             =   1650
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   7
            Left            =   1050
            Top             =   1905
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   6
            Left            =   465
            Top             =   1650
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16711935
            Caption         =   "next"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   6
            Left            =   2205
            TabIndex        =   10
            Top             =   1650
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   6
            Left            =   1950
            TabIndex        =   11
            Top             =   1650
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   7
            Left            =   465
            Top             =   1905
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16576
            Caption         =   "fout"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   7
            Left            =   2205
            TabIndex        =   12
            Top             =   1905
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   7
            Left            =   1950
            TabIndex        =   13
            Top             =   1905
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   4
            Left            =   465
            Top             =   1140
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16711680
            Caption         =   "tea 1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   5
            Left            =   465
            Top             =   1395
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16711680
            Caption         =   "tea 2"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   8
            Left            =   465
            Top             =   2160
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16744576
            Caption         =   "end"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   8
            Left            =   1950
            TabIndex        =   14
            Top             =   2160
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   4
            Left            =   1050
            Top             =   1140
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopPosition 
            Height          =   255
            Index           =   5
            Left            =   1050
            Top             =   1395
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   4
            Left            =   2205
            TabIndex        =   15
            Top             =   1140
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   4
            Left            =   1950
            TabIndex        =   16
            Top             =   1140
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   5
            Left            =   2205
            TabIndex        =   17
            Top             =   1395
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   5
            Left            =   1950
            TabIndex        =   18
            Top             =   1395
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxLoopName 
            Height          =   255
            Index           =   9
            Left            =   465
            Top             =   2415
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   49152
            Caption         =   "vol"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel asxTrackvolume 
            Height          =   255
            Index           =   9
            Left            =   1050
            Top             =   2415
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSComCtl2.UpDown pdpTrackVolume 
            Height          =   255
            Left            =   2205
            TabIndex        =   19
            Top             =   2415
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   450
            _Version        =   393216
            Max             =   6
            Min             =   -6
            Enabled         =   0   'False
         End
         Begin ARButtonCtrl.ARButton cmdLoopSet 
            Height          =   255
            Index           =   9
            Left            =   1950
            TabIndex        =   20
            Top             =   2415
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   8
            Left            =   2205
            TabIndex        =   21
            Top             =   2160
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   0
            Left            =   2460
            TabIndex        =   22
            Top             =   120
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   1
            Left            =   2460
            TabIndex        =   23
            Top             =   375
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   2
            Left            =   2460
            TabIndex        =   24
            Top             =   630
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   3
            Left            =   2460
            TabIndex        =   25
            Top             =   885
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   4
            Left            =   2460
            TabIndex        =   26
            Top             =   1140
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   5
            Left            =   2460
            TabIndex        =   27
            Top             =   1395
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   6
            Left            =   2460
            TabIndex        =   28
            Top             =   1650
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   7
            Left            =   2460
            TabIndex        =   29
            Top             =   1905
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopDelete 
            Height          =   255
            Index           =   8
            Left            =   2460
            TabIndex        =   30
            Top             =   2160
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton CommandPlay 
            Height          =   375
            Left            =   480
            TabIndex        =   35
            Top             =   3520
            Visible         =   0   'False
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   49152
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "PLAY"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton CommandStop 
            Height          =   375
            Left            =   480
            TabIndex        =   36
            Top             =   3520
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   255
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "STOP"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton CommandOK 
            Height          =   375
            Left            =   480
            TabIndex        =   37
            Top             =   3960
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   33023
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "OK"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPanel asxPowerIntroName 
            Height          =   255
            Left            =   465
            Top             =   2925
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16576
            Caption         =   "pow"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   65535
         End
         Begin AIFCmp1.asxPanel asxPowerIntro 
            Height          =   255
            Left            =   1050
            Top             =   2925
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "00:00.000"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdPowerIntroSet 
            Height          =   255
            Left            =   1950
            TabIndex        =   44
            Top             =   2910
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdPowerIntroDelete 
            Height          =   255
            Left            =   2460
            TabIndex        =   45
            Top             =   2910
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "X"
            ForeColor       =   -2147483640
            ForeColorOnMouse=   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdLoopPlay 
            Height          =   255
            Index           =   9
            Left            =   2205
            TabIndex        =   46
            Top             =   2910
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   ""
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Arrow           =   1
         End
         Begin AIFCmp1.asxPanel asxPowerIntroDuckVolume 
            Height          =   255
            Left            =   1050
            Top             =   3195
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            ShadowColor     =   -2147483628
            ShadowDkColor   =   -2147483628
            Caption         =   "0 dB"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin ARButtonCtrl.ARButton cmdPowerIntroDuckVolumeSet 
            Height          =   255
            Left            =   1950
            TabIndex        =   47
            Top             =   3195
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Caption         =   "..."
            ForeColor       =   -2147483630
            BackColorOnMouse=   -2147483633
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSComCtl2.UpDown pdpPowerIntroDuckVolume 
            Height          =   255
            Left            =   1950
            TabIndex        =   48
            Top             =   3190
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   450
            _Version        =   393216
            Max             =   0
            Min             =   -9
            Enabled         =   0   'False
         End
         Begin AIFCmp1.asxPanel asxPowerIntroDuck 
            Height          =   255
            Left            =   465
            Top             =   3195
            Width           =   540
            _ExtentX        =   953
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   16576
            Caption         =   "duck"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   65535
         End
         Begin AIFCmp1.asxPowerButton CommandOK_Teaser 
            Height          =   375
            Left            =   1680
            TabIndex        =   56
            Top             =   3960
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   16711680
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "TEASER"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton CommandCancel 
            Height          =   375
            Left            =   1680
            TabIndex        =   57
            Top             =   3520
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   4210752
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "MÉGSEM"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
      End
      Begin AIFCmp1.asxPanel asxCursorPosition 
         Height          =   375
         Index           =   1
         Left            =   7200
         Top             =   3750
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightDkColor=   -2147483628
         ShadowColor     =   -2147483628
         ShadowDkColor   =   -2147483628
         Caption         =   "00:00.000"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel asxSelectedView 
         Height          =   375
         Left            =   2400
         Top             =   3750
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   4210752
         HighlightDkColor=   -2147483628
         ShadowColor     =   -2147483628
         ShadowDkColor   =   -2147483628
         Caption         =   "00:00.000"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel asxViewStart 
         Height          =   375
         Left            =   120
         Top             =   3750
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightDkColor=   -2147483628
         ShadowColor     =   -2147483628
         ShadowDkColor   =   -2147483628
         Caption         =   "00:00.000"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel asxViewEnd 
         Height          =   375
         Left            =   1260
         Top             =   3750
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightDkColor=   -2147483628
         ShadowColor     =   -2147483628
         ShadowDkColor   =   -2147483628
         Caption         =   "00:00.000"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton cmdLoopBack 
         Height          =   375
         Left            =   6360
         TabIndex        =   39
         Top             =   3750
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16711680
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "<<"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton cmdLoopForward 
         Height          =   375
         Left            =   8520
         TabIndex        =   40
         Top             =   3750
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16711680
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   ">>"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton cmdZoom 
         Height          =   375
         Index           =   0
         Left            =   3600
         TabIndex        =   41
         Top             =   3750
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   128
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "zoom IN"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton cmdZoom 
         Height          =   375
         Index           =   1
         Left            =   4530
         TabIndex        =   42
         Top             =   3750
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   128
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "zoom OUT"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
   End
End
Attribute VB_Name = "frm42NetCueEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' important subs
' showLoopValues
' setLoopLayout
' CommandOK_Browser_Click

Private disablePeakNow As Boolean
Dim peakLastCalled As Long

Private element_down_X(1) As Single
Private elementDown(1) As Boolean

Public callerForm As Form
Public cueEditorID As Long

Public CueEditorCalledFrom As String
Public browserForm As Form
Private CueEditorNonClientHeight As Single

Private canShow_StartCue As Boolean
Private canShow_NextCue As Boolean
Private canShow_FadeCue As Boolean
Private canShow_EndCue As Boolean

Dim nViewWidthInPixels As Long
Dim nViewWidthInMs As Long

' values returned by WaveAnalysisStop event
Dim m_nTotalWavePeaks As Long

' values referred to the zoomed waveform picture Pictureloop
Dim m_nPosInMs As Long
Dim m_nSelectedPosInMs As Long

' last selected sound range
Dim m_nLoopStartPosInMs As Long
Dim m_nLoopEndPosInMs As Long

Dim m_hBitmap

Dim m_ZoomRange As Long


Dim selectedLoop As String
Dim soundLoaded As Boolean

Dim cursorDown_X As Single
Dim cursorDown As Boolean
Dim cursorDiff As Integer

Dim BottomKnobDown_X As Single
Dim BottomKnobDown As Boolean

Dim powerIntroDown_X As Single
Dim powerIntroDown As Boolean

Public powerIntroOn As Boolean
Public COND_PowerIntroCanPlayFromStart As Boolean
Public COND_PowerIntroCanPlayFromMiddle As Boolean
Public COND_PowerIntroCanFadeBack As Boolean

Dim blnPowerIntroIsVisible As Boolean

Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Const SM_CYCAPTION = 4
Private Const SM_CYBORDER = 6
Private Const SM_CXFRAME = 32
Private Const SM_CYFRAME = 33

'Private Sub Command1_Click()
'    Unload Me
'    Set frm42NetCueEditor = Nothing
'End Sub


Private Function NonClinetHeight_CueEditor() As Single
On Error GoTo ErrorHandler
    
    Dim FrameH As Single
    Dim CaptionH As Single
    Dim BorderH As Single
    
    FrameH = GetSystemMetrics(SM_CYFRAME)     ' Total height, Top + Bottom
    CaptionH = GetSystemMetrics(SM_CYCAPTION)
    BorderH = GetSystemMetrics(SM_CYBORDER)   ' Border around Client area
    NonClinetHeight_CueEditor = FrameH + CaptionH + (BorderH * 2)
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getTitleHeight: " & Err.Description & " " & Erl)
End Function

Private Function NonClinetWidth_CueEditor() As Single
On Error GoTo ErrorHandler
    
    Dim FrameH As Single
    Dim CaptionH As Single
    Dim BorderH As Single
    
    'FrameH = GetSystemMetrics(SM_CYFRAME)     ' Total height, Top + Bottom
    'CaptionH = GetSystemMetrics(SM_CYCAPTION)
    BorderH = GetSystemMetrics(SM_CYBORDER)   ' Border around Client area
    NonClinetWidth_CueEditor = (BorderH * 2)
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getTitleHeight: " & Err.Description & " " & Erl)
End Function
















Private Sub pctCursor_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    cursorDown_X = X
    cursorDown = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctCursor_MouseDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub pctCursor_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim newleft As Single
    
    SetMouseCursor IDC_HAND
    
    If Button = 2 Then Exit Sub
    If cursorDown = False Then Exit Sub
    
    newleft = pctCursor.Left - cursorDown_X + X
    
    pctCursor.Move newleft, pctCursor.top
    
    Call adjustLoopPosition(newleft + cursorDiff)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctCursor_MouseMove: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub pctCursor_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    cursorDown = False
    SetMouseCursor IDC_ARROW
    showLoopValues
    
    If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then Call playSoundInRange
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctCursor_MouseUp: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub lblLoop_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    Call cmdLoopSet_Click(Index)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "lblLoop_MouseDown: " & Err.Number & "  " & Err.Description)
End Sub





Private Sub pctSpaceLoop_Click()
On Error GoTo ErrorHandler
    
    'frmSoundSource.ZOrder 0
    pctSpaceLoop.SetFocus       ' this added 20110725 set focus back to this form after click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctSpaceLoop_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub pctBottomKnob_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    BottomKnobDown_X = X
    BottomKnobDown = True
    asxViewInformation.Visible = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctBottomKnob_MouseDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub pctBottomKnob_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim newleft As Single
    
    SetMouseCursor IDC_HAND
    
    If Button = 2 Then Exit Sub
    If BottomKnobDown = False Then Exit Sub
    
    newleft = pctBottomKnob.Left - BottomKnobDown_X + X
    If newleft <= 0 Then newleft = 0
    If newleft >= (pctHorizontalScroll.Width * Screen.TwipsPerPixelX) - pctBottomKnob.Width Then newleft = pctHorizontalScroll.Width * Screen.TwipsPerPixelX - pctBottomKnob.Width
    
    pctBottomKnob.Move newleft, pctBottomKnob.top
    asxViewInformation.Caption = getThisPositionByBottomKnob
    asxViewInformation.Left = pctBottomKnob.Left + pctBottomKnob.Width + 10
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctBottomKnob_MouseMove: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub pctBottomKnob_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    BottomKnobDown = False
    SetMouseCursor IDC_ARROW
    
    asxViewInformation.Visible = False
    
    findThisPositionByBottomKnob
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctBottomKnob_MouseUp: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub fraPowerIntro_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    powerIntroDown_X = X
    powerIntroDown = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fraPowerIntro_MouseDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub fraPowerIntro_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim newleft As Single
    
    SetMouseCursor IDC_HAND
    
    If Button = 2 Then Exit Sub
    If powerIntroDown = False Then Exit Sub
    
    newleft = fraPowerIntro.Left - powerIntroDown_X + X
    If newleft <= 4 Then newleft = 4
    
'    If LOOP_StartCue > 0 Then
'        If newleft <= lblLoop(0).Left Then newleft = lblLoop(0).Left + 4
'    End If
    
    fraPowerIntro.Move newleft, fraPowerIntro.top
    lblPowerIntroInfo.Left = fraPowerIntro.Left + fraPowerIntro.Width + 10
    Call adjustPowerIntroPosition(newleft)
    'Call adjustLoopPosition(newleft + cursorDiff)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fraPowerIntro_MouseMove: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub fraPowerIntro_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    powerIntroDown = False
    SetMouseCursor IDC_ARROW
    
    'If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then Call playSoundInRange
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fraPowerIntro_MouseUp: " & Err.Number & "  " & Err.Description)
End Sub



Public Sub cueEditor_loadSound(ByVal FileName As String)
On Error GoTo ErrorHandler
    
    Me.MousePointer = vbHourglass
    
    soundLoaded = False
    selectedLoop = "main"
    unHighlightSelectedLoop
    hideLoopComponents
    
    commandPlay.Visible = False
    CommandStop.Visible = True
    
    With PictureLoop
        .Visible = False
        .AutoRedraw = True
        .Cls
        .AutoRedraw = False
        .Visible = True
    End With
    
    ' load the sound inside the player
    If Amp3Cue.LoadSound(0, FileName) = ERR_NOERROR Then
        Me.MousePointer = vbDefault
        
        
        
        ' request full waveform analysis using different resolutions depending upon the song's duration
        Dim nDurationInMs As Long
        nDurationInMs = Amp3Cue.GetSoundDuration(0)
         
        Amp3Cue.Waveform.AnalyzeFullSound 0, getWaveformResolutionByLength(nDurationInMs)
        Timer1.Enabled = True
        
    Else
        Me.MousePointer = vbDefault
        MsgBox "Cannot load file " & FileName & " " & Amp3Cue.LastError
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cueEditor_loadSound: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_SoundLoaded(ByVal nPlayer As Integer, ByVal nItemIndex As Integer)
On Error GoTo ErrorHandler
    
    'Debug.Print "SoundPlaying"
    
    commandPlay.Visible = True
    CommandStop.Visible = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_SoundLoaded: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_SoundPlaying(ByVal nPlayer As Integer)
On Error GoTo ErrorHandler
    
    'Debug.Print "SoundPlaying"
    
    commandPlay.Visible = False
    CommandStop.Visible = True
    
    
    'frm42SoundBrowser.Caption = Now '"Playing: " & nPlayer & " " & Amp3Cue.GetPlaybackTimeString(0, BOOL_TRUE, BOOL_TRUE)   'Amp3Cue.GetSoundDuration(0)
    

'    Text1.text = Amp3Cue.GetCurrentPos(0) & " < " & LOOP_PowerIntroPos   'Now '   powerIntroOn & " " & nCurrPositionInMsPublic & " >= " & LOOP_PowerIntroPos
'
'    If Amp3Cue.GetCurrentPos(0) < LOOP_PowerIntroPos Then
'        COND_PowerIntroCanPlay = True
'    Else
'        COND_PowerIntroCanPlay = False
'    End If
'
'
'    'nCurrPositionInMsPublic = Amp3Cue.GetCurrentPos(0)
'
'    Text1.text = Text1.text & vbNewLine & COND_PowerIntroCanPlay
    
'    If powerIntroOn = False Then
'        If nCurrPositionInMsPublic >= LOOP_PowerIntroPos Then
'            powerIntroOn = True
'            Call playPowerIntro(LOOP_PowerIntroID, 0) 'LOOP_PowerIntroPos / 1000)
'        End If
'    End If
'    ' =
    
    'Timer1.Enabled = False
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_SoundPlaying: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_SoundDone(ByVal nPlayer As Integer)
On Error GoTo ErrorHandler
    
    'Debug.Print "SoundDone"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_SoundDone: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_SoundStopped(ByVal nPlayer As Integer)
On Error GoTo ErrorHandler
    
    'Debug.Print "stopped"
    
    trackerAction_CreateCommandAndSendToApplication "TRANSFER_pfl_sto"
    
    LevelMeter1.Level = 10
    LevelMeter2.Level = 10
    
    commandPlay.Visible = True
    CommandStop.Visible = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_SoundStopped: " & Err.Number & "  " & Err.Description)
End Sub


Private Sub Amp3Cue_VUMeterValueChange(ByVal nPlayer As Integer, ByVal nPeakLeft As Integer, ByVal nPeakRight As Integer)
On Error GoTo ErrorHandler

    '327/2=163
    
    If disablePeakNow = True Then Exit Sub
    If defDisableCueEditorPeak = 1 Then Exit Sub
    
    peakLastCalled = peakLastCalled + 1
    If peakLastCalled Mod 4 = 0 Then
        peakLastCalled = 1
       
        LevelMeter1.Level = nPeakLeft \ 164
        LevelMeter2.Level = nPeakRight \ 164
    End If
      
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_VUMeterValueChange: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_WaveAnalysisPerc(ByVal nPlayer As Integer, ByVal nPercentage As Integer)
On Error GoTo ErrorHandler
    
    pgbLoadingLoop.value = nPercentage
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_WaveAnalysisPerc: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_WaveAnalysisStart(ByVal nPlayer As Integer)
On Error GoTo ErrorHandler

    pgbLoadingLoop.Visible = True
    pgbLoadingLoop.value = 0
    'moveFormElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_WaveAnalysisStart: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3Cue_WaveAnalysisStop(ByVal nPlayer As Integer, ByVal nTotalPeaksDetected As Long, ByVal fPeakDurationInMs As Single)
On Error GoTo ErrorHandler
    
    pgbLoadingLoop.Visible = False
    
    ' store detected peaks
    m_nTotalWavePeaks = nTotalPeaksDetected
    
'    ' get the view over the selected range
'    If m_hBitmap <> 0 Then
'        DeleteObject m_hBitmap
'    End If
    
    m_nLoopStartPosInMs = 0
    m_nLoopEndPosInMs = Amp3Cue.GetSoundDuration(0)
    
    'm_hBitmap = Amp3Cue.Waveform.BitmapViewSaveToMemory(0, 0, -1, PictureLoop.Width, PictureLoop.Height, WAVEFORM_TYPE_MIXED)
    'm_hBitmap = Amp3Cue.Waveform.CreateMemoryBitmapView(0, 0, -1, PictureLoop.Width, PictureLoop.Height, WAVEFORM_TYPE_MIXED)
    
    m_ZoomRange = m_nLoopEndPosInMs
    
    If metaDataAddNew = False And metaDataChangeSound = False Then
        'Debug.Print "case1"
        soundLoaded = openLoop(cueEditorID, m_nLoopEndPosInMs)
    Else
        'Debug.Print "case2"
        LOOP_PowerIntroID = 0
        LOOP_PowerIntroPos = 0
        LOOP_PowerIntroDuck = 0
        LOOP_PowerIntroTitle = ""
        LOOP_PowerIntroMSLength = 0
        frm42NetCueEditor.setPowerIntroVisible (False)
          
        LOOP_StartCue = 0
        LOOP_Intro = 0
        LOOP_LoopStart = 0
        LOOP_LoopEnd = 0
        LOOP_SelStart = 0
        LOOP_SelEnd = 0
          
        LOOP_Length = m_nLoopEndPosInMs
              
        'LOOP_File = Amp3Cue.gets
        LOOP_Title = ""
              
        LOOP_IntVolume = 0
        LOOP_Volume = SetVolume(LOOP_IntVolume)
        
        LOOP_Total = m_nLoopEndPosInMs
        LOOP_TrackEnd = LOOP_Total
          
        LOOP_Outro = LOOP_TrackEnd
        LOOP_FadeOutCue = LOOP_TrackEnd
        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
        soundLoaded = True
    End If
    
    asxCursorPosition(0).Caption = GetShortMSTime(LOOP_Total / 1000) ' total
    asxViewStart.Caption = GetShortMSTime(0)
    asxViewEnd.Caption = asxCursorPosition(0).Caption
    asxSelectedView.Caption = asxCursorPosition(0).Caption
    
    setLoopLayout CueEditorCalledFrom
    checkTeaserAndEnableButton
    
    
    
    
    pdpTrackVolume.value = LOOP_IntVolume
    asxTrackvolume(9).Caption = LOOP_IntVolume & " dB"
    
    ' by new sound, initial volume is 50
    If LOOP_Volume = 0 Then LOOP_Volume = 50
    
    Call Amp3Cue.SetPlayerVolume(0, LOOP_Volume)
    
    setActualWaveformRange
    
    'moveFormElements

    
'    If whichCue = "signal" Then
'        frmSoundSource.cmdDatabaseSignalOK.Enabled = True
'    Else
'        frmSoundSource.cmdDatabaseSongOK.Enabled = True
'    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3Cue_WaveAnalysisStop: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub checkTeaserAndEnableButton()
On Error GoTo ErrorHandler
    
    If CueEditorCalledFrom <> "soundbrowser" Then Exit Sub
   
    If LOOP_SelEnd > LOOP_SelStart Then
        setButton CommandOK_Teaser, True, vbBlue
    Else
        setButton CommandOK_Teaser, False, vbBlue
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkTeaserAndEnableButton: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


 
Public Sub setActualWaveformRange()
On Error GoTo ErrorHandler
    
    If m_nLoopEndPosInMs = 0 Then m_nLoopEndPosInMs = -1
    
    Call setWaveformRange(m_nLoopStartPosInMs, m_nLoopEndPosInMs)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setActualWaveformRange: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub showLoopValues()
On Error GoTo ErrorHandler
    
    ' startcue
    If canShow_StartCue = True Then
        If LOOP_StartCue > 0 Then
            asxLoop(0).Visible = True: asxLoop(0).ZOrder 0
            lblLoop(0).Visible = True: lblLoop(0).ZOrder 0
            
            asxLoopPosition(0).Caption = GetShortMSTime(LOOP_StartCue / 1000)  ' startcue
            Call placeThisComponentOnPosition(asxLoop(0), LOOP_StartCue)
            
            lblLoop(0).Left = asxLoop(0).Left
            lblLoopPlay(0).Left = lblLoop(0).Left + lblLoop(0).Width
        Else
            asxLoop(0).Visible = False
            lblLoop(0).Visible = False
            lblLoopPlay(0).Visible = False  ' hide this too after delete of cue point ' added 20110725
            
            asxLoopPosition(0).Caption = "00:00.000"
        End If
    Else
        asxLoop(0).Visible = False
        lblLoop(0).Visible = False
        lblLoopPlay(0).Visible = False
        asxLoopPosition(0).Caption = GetShortMSTime(LOOP_StartCue / 1000)  ' startcue
    End If
    
    ' intro
    If LOOP_Intro > 0 Then
        asxLoop(1).Visible = True: asxLoop(1).ZOrder 0
        lblLoop(1).Visible = True: lblLoop(1).ZOrder 0
        
        asxLoopPosition(1).Caption = GetShortMSTime((LOOP_Intro - LOOP_StartCue) / 1000)
        Call placeThisComponentOnPosition(asxLoop(1), LOOP_Intro)
        
        lblLoop(1).Left = asxLoop(1).Left
        lblLoopPlay(1).Left = lblLoop(1).Left + lblLoop(1).Width
    Else
        asxLoop(1).Visible = False
        lblLoop(1).Visible = False
        lblLoopPlay(1).Visible = False
        
        asxLoopPosition(1).Caption = "00:00.000"
    End If
    
    ' loop start
    If LOOP_LoopStart > 0 Then
        asxLoop(2).Visible = True: asxLoop(2).ZOrder 0
        lblLoop(2).Visible = True: lblLoop(2).ZOrder 0
        
        asxLoopPosition(2).Caption = GetShortMSTime((LOOP_LoopStart - LOOP_StartCue) / 1000)
        Call placeThisComponentOnPosition(asxLoop(2), LOOP_LoopStart)
        
        lblLoop(2).Left = asxLoop(2).Left
        lblLoopPlay(2).Left = lblLoop(2).Left + lblLoop(2).Width
    Else
        asxLoop(2).Visible = False
        lblLoop(2).Visible = False
        lblLoopPlay(2).Visible = False
        
        asxLoopPosition(2).Caption = "00:00.000"
    End If
    
    ' loop end
    If LOOP_LoopEnd > 0 Then
        asxLoop(3).Visible = True: asxLoop(3).ZOrder 0
        lblLoop(3).Visible = True: lblLoop(3).ZOrder 0
        
        asxLoopPosition(3).Caption = GetShortMSTime((LOOP_LoopEnd - LOOP_StartCue) / 1000)
        Call placeThisComponentOnPosition(asxLoop(3), LOOP_LoopEnd)
        
        lblLoop(3).Left = asxLoop(3).Left
        lblLoopPlay(3).Left = lblLoop(3).Left + lblLoop(3).Width
    Else
        asxLoop(3).Visible = False
        lblLoop(3).Visible = False
        lblLoopPlay(3).Visible = False
        
        asxLoopPosition(3).Caption = "00:00.000"
    End If
    
    ' teaser start
    If LOOP_SelStart > 0 Then
        asxLoop(4).Visible = True: asxLoop(4).ZOrder 0
        lblLoop(4).Visible = True: lblLoop(4).ZOrder 0
        
        asxLoopPosition(4).Caption = GetShortMSTime((LOOP_SelStart - LOOP_StartCue) / 1000)
        Call placeThisComponentOnPosition(asxLoop(4), LOOP_SelStart)
        
        lblLoop(4).Left = asxLoop(4).Left
        lblLoopPlay(4).Left = lblLoop(4).Left + lblLoop(4).Width
    Else
        asxLoop(4).Visible = False
        lblLoop(4).Visible = False
        lblLoopPlay(4).Visible = False
        
        asxLoopPosition(4).Caption = "00:00.000"
    End If
    
    ' teaser end
    checkTeaserAndEnableButton
    
    If LOOP_SelEnd > 0 Then
        asxLoop(5).Visible = True: asxLoop(5).ZOrder 0
        lblLoop(5).Visible = True: lblLoop(5).ZOrder 0
        
        asxLoopPosition(5).Caption = GetShortMSTime((LOOP_SelEnd - LOOP_StartCue) / 1000)
        Call placeThisComponentOnPosition(asxLoop(5), LOOP_SelEnd)
        
        lblLoop(5).Left = asxLoop(5).Left
        lblLoopPlay(5).Left = lblLoop(5).Left + lblLoop(5).Width
    Else
        asxLoop(5).Visible = False
        lblLoop(5).Visible = False
        lblLoopPlay(5).Visible = False
        
        asxLoopPosition(5).Caption = "00:00.000"
    End If

    ' next start
    If canShow_NextCue = True Then
        If LOOP_Outro > 0 Then
            asxLoop(6).Visible = True: asxLoop(6).ZOrder 0
            lblLoop(6).Visible = True: lblLoop(6).ZOrder 0
            
            asxLoopPosition(6).Caption = GetShortMSTime((LOOP_Outro - LOOP_StartCue) / 1000)
            Call placeThisComponentOnPosition(asxLoop(6), LOOP_Outro)
            
            lblLoop(6).Left = asxLoop(6).Left - lblLoop(6).Width
            lblLoopPlay(6).Left = lblLoop(6).Left - lblLoopPlay(6).Width
        Else
            asxLoop(6).Visible = False
            lblLoop(6).Visible = False
            lblLoopPlay(6).Visible = False
            
            asxLoopPosition(6).Caption = "00:00.000"
        End If
    Else
        asxLoop(6).Visible = False
        lblLoop(6).Visible = False
        lblLoopPlay(6).Visible = False
        asxLoopPosition(6).Caption = GetShortMSTime((LOOP_Outro - LOOP_StartCue) / 1000)
    End If
    
    ' fadeout cue
    If canShow_FadeCue = True Then
        If LOOP_FadeOutCue > 0 Then
            asxLoop(7).Visible = True: asxLoop(7).ZOrder 0
            lblLoop(7).Visible = True: lblLoop(7).ZOrder 0
            
            asxLoopPosition(7).Caption = GetShortMSTime((LOOP_FadeOutCue - LOOP_StartCue) / 1000)
            Call placeThisComponentOnPosition(asxLoop(7), LOOP_FadeOutCue)
            
            lblLoop(7).Left = asxLoop(7).Left - lblLoop(7).Width
            lblLoopPlay(7).Left = lblLoop(7).Left - lblLoopPlay(7).Width
        Else
            asxLoop(7).Visible = False
            lblLoop(7).Visible = False
            lblLoopPlay(7).Visible = False
            
            asxLoopPosition(7).Caption = "00:00.000"
        End If
    Else
        asxLoop(7).Visible = False
        lblLoop(7).Visible = False
        lblLoopPlay(7).Visible = False
        asxLoopPosition(7).Caption = GetShortMSTime((LOOP_FadeOutCue - LOOP_StartCue) / 1000)
    End If
    
    If LOOP_PowerIntroMSLength > 0 Then
        fraPowerIntro.Visible = True
        asxPowerIntro.Caption = GetShortMSTime((LOOP_PowerIntroPos) / 1000)
        
        Call placePowerIntroOnPosition(fraPowerIntro, LOOP_PowerIntroPos)
    Else
        fraPowerIntro.Visible = False
        asxPowerIntro.Caption = "00:00.000"
    End If
    
    If canShow_EndCue = True Then
        ' track end
        If LOOP_TrackEnd > 0 Then
            asxLoop(8).Visible = True: asxLoop(8).ZOrder 0
            lblLoop(8).Visible = True: lblLoop(8).ZOrder 0
            
            asxLoopPosition(8).Caption = GetShortMSTime((LOOP_TrackEnd - LOOP_StartCue) / 1000)
            Call placeThisComponentOnPosition(asxLoop(8), LOOP_TrackEnd)
            
            lblLoop(8).Left = asxLoop(8).Left - lblLoop(8).Width
            lblLoopPlay(8).Left = lblLoop(8).Left - lblLoopPlay(8).Width
        Else
            asxLoop(8).Visible = False
            lblLoop(8).Visible = False
            lblLoopPlay(8).Visible = False
            
            asxLoopPosition(8).Caption = "00:00.000"
        End If
    Else
        asxLoop(8).Visible = False
        lblLoop(8).Visible = False
        lblLoopPlay(8).Visible = False
        asxLoopPosition(8).Caption = GetShortMSTime((LOOP_TrackEnd - LOOP_StartCue) / 1000)
    End If
    
    asxCursorPosition(1).Caption = Amp3Cue.GetFormattedTime(0, m_nPosInMs, BOOL_FALSE, BOOL_TRUE)
    Call placeThisComponentOnPosition(asxCursor, m_nPosInMs)
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("EDIT-ERR", "showLoopValues: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub setWaveformRange(nStartPos As Long, nEndPos As Long)
On Error GoTo ErrorHandler
    
'    If m_hBitmap <> 0 Then
'        DeleteObject m_hBitmap
'    End If
    
    asxViewStart.Caption = GetShortMSTime(nStartPos / 1000)
    asxViewEnd.Caption = GetShortMSTime(nEndPos / 1000)
    asxSelectedView.Caption = GetShortMSTime((nEndPos - nStartPos) / 1000)
    
    'AdminWrite "nStartPos: " & nStartPos & " nEndPos: " & nEndPos
    
    m_nLoopStartPosInMs = nStartPos
    m_nLoopEndPosInMs = nEndPos
    
    'm_hBitmap = Amp3Cue.Waveform.BitmapViewSaveToMemory(0, nStartPos, nEndPos, PictureLoop.Width, PictureLoop.Height, WAVEFORM_TYPE_MIXED)
    
    MMS_DrawWaveform
    showLoopValues
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setWaveformRange: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub placeThisComponentOnPosition(selComponent As asxBars, nSelPos As Long)
On Error GoTo ErrorHandler
  
    ' get the milliseconds per pixel on the zoomed bitmap
    nViewWidthInPixels = PictureLoop.Width
    nViewWidthInMs = m_nLoopEndPosInMs - m_nLoopStartPosInMs
    Dim fPixelDurationInMs As Single
    fPixelDurationInMs = nViewWidthInMs / nViewWidthInPixels
   
    ' port the position on the bitmap
    Dim nPositionOffsetInMs As Long
    Dim nPositionOffsetInPixels As Long
    nPositionOffsetInMs = nSelPos - m_nLoopStartPosInMs
    nPositionOffsetInPixels = nPositionOffsetInMs / fPixelDurationInMs
    
    selComponent.Left = nPositionOffsetInPixels - 1
    selComponent.ZOrder 0

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "placeThisComponentOnPosition: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub placePowerIntroOnPosition(selComponent As PictureBox, nSelPos As Long)
On Error GoTo ErrorHandler
    'Exit Sub
    If powerIntroDown = True Then Exit Sub
    
    Dim thisWidth As Long
    Static prevWidth As Long
    
    ' get the milliseconds per pixel on the zoomed bitmap
    nViewWidthInPixels = PictureLoop.Width
    nViewWidthInMs = m_nLoopEndPosInMs - m_nLoopStartPosInMs
    Dim fPixelDurationInMs As Single
    fPixelDurationInMs = nViewWidthInMs / nViewWidthInPixels
   
    ' port the position on the bitmap
    Dim nPositionOffsetInMs As Long
    Dim nPositionOffsetInPixels As Long
    nPositionOffsetInMs = nSelPos - m_nLoopStartPosInMs
    nPositionOffsetInPixels = nPositionOffsetInMs / fPixelDurationInMs
    
    selComponent.Left = nPositionOffsetInPixels - 1
    
    
    'nViewWidthInMs : PictureLoop.width = LOOP_PowerIntro : selComponent.width
    
    thisWidth = (pctPowerIntroHolder.Width * LOOP_PowerIntroMSLength) / nViewWidthInMs
    selComponent.Width = thisWidth
    If prevWidth <> thisWidth Then
        Call WaveFormDrawPowerIntro
    End If
    prevWidth = selComponent.Width
    
    lblPowerIntroInfo.Left = selComponent.Left + selComponent.Width + 10
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "placePowerIntroOnPosition: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub adjustPowerIntroPosition(X As Single)
On Error GoTo ErrorHandler
    
    Dim positionInMS As Long
    
    Dim fPixelDurationInMs As Single
    fPixelDurationInMs = nViewWidthInMs / nViewWidthInPixels
    
    positionInMS = m_nLoopStartPosInMs + (X * fPixelDurationInMs)
    
    LOOP_PowerIntroPos = positionInMS
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "adjustPowerIntroPosition: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub adjustLoopPosition(X As Single)
On Error GoTo ErrorHandler
    
    Dim positionInMS As Long
    
    ' get the milliseconds per pixel on the zoomed bitmap
    nViewWidthInPixels = PictureLoop.Width
    nViewWidthInMs = m_nLoopEndPosInMs - m_nLoopStartPosInMs
    Dim fPixelDurationInMs As Single
    fPixelDurationInMs = nViewWidthInMs / nViewWidthInPixels
    
    positionInMS = m_nLoopStartPosInMs + (X * fPixelDurationInMs)

    Select Case selectedLoop
        Case "startcue"
            LOOP_StartCue = positionInMS
        Case "intro"
            LOOP_Intro = positionInMS
        Case "loopstart"
            LOOP_LoopStart = positionInMS
        Case "loopend"
            LOOP_LoopEnd = positionInMS
        Case "selstart"
            LOOP_SelStart = positionInMS
        Case "selend"
            LOOP_SelEnd = positionInMS
        Case "nextstart"
            LOOP_Outro = positionInMS
            If LOOP_Outro > LOOP_TrackEnd Then LOOP_Outro = LOOP_TrackEnd
        Case "fadeout"
            LOOP_FadeOutCue = positionInMS
            If LOOP_FadeOutCue > LOOP_TrackEnd Then LOOP_FadeOutCue = LOOP_TrackEnd
        Case "trackend"
            LOOP_TrackEnd = positionInMS
            If LOOP_TrackEnd < LOOP_Outro Then LOOP_Outro = LOOP_TrackEnd
            If LOOP_TrackEnd < LOOP_FadeOutCue Then LOOP_FadeOutCue = LOOP_TrackEnd
        Case "main"
            m_nPosInMs = positionInMS
    End Select
    
    m_nSelectedPosInMs = positionInMS
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "adjustLoopPosition: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub setCursorPointPosition()
On Error GoTo ErrorHandler
    
    Dim posInPixels As Long
    Dim cursorCaption As String
    Dim cursorInfoPositionOffset As Integer
    
    Select Case selectedLoop
        Case "startcue"
            posInPixels = asxLoop(0).Left
            cursorCaption = "START: " & asxLoopPosition(0).Caption
            cursorInfoPositionOffset = 1
        Case "intro"
            posInPixels = asxLoop(1).Left
            cursorCaption = "INTRO: " & asxLoopPosition(1).Caption
            cursorInfoPositionOffset = 1
        Case "loopstart"
            posInPixels = asxLoop(2).Left
            cursorCaption = "LOOP START: " & asxLoopPosition(2).Caption
            cursorInfoPositionOffset = 1
        Case "loopend"
            posInPixels = asxLoop(3).Left
            cursorCaption = "LOOP END: " & asxLoopPosition(3).Caption
            cursorInfoPositionOffset = 1
        Case "selstart"
            posInPixels = asxLoop(4).Left
            cursorCaption = "TEASER START: " & asxLoopPosition(4).Caption
            cursorInfoPositionOffset = 1
        Case "selend"
            posInPixels = asxLoop(5).Left
            cursorCaption = "TEASER END: " & asxLoopPosition(5).Caption
            cursorInfoPositionOffset = 1
        Case "nextstart"
            posInPixels = asxLoop(6).Left
            cursorCaption = "NEXT START: " & asxLoopPosition(6).Caption
            cursorInfoPositionOffset = -1
        Case "fadeout"
            posInPixels = asxLoop(7).Left
            cursorCaption = "FADEOUT: " & asxLoopPosition(7).Caption
            cursorInfoPositionOffset = -1
        Case "trackend"
            posInPixels = asxLoop(8).Left
            cursorCaption = "TRACK END: " & asxLoopPosition(8).Caption
            cursorInfoPositionOffset = -1
        Case "main", ""
            posInPixels = asxCursor.Left
            cursorCaption = "CURSOR: " & asxCursorPosition(1).Caption
            cursorInfoPositionOffset = 1
    End Select
    
    pctCursor.Left = posInPixels - cursorDiff
    If cursorInfoPositionOffset = 1 Then
        asxCursorInformation.Left = pctCursor.Left + (cursorInfoPositionOffset * (pctCursor.Width + 4))
    Else
        asxCursorInformation.Left = pctCursor.Left + (cursorInfoPositionOffset * (asxCursorInformation.Width + 4))
    End If
    asxCursorInformation.Caption = cursorCaption
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCursorPointPosition: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub PictureLoop_Click()
On Error GoTo ErrorHandler
    
    'frmSoundSource.ZOrder 0
    pctSpaceLoop.SetFocus       ' this added 20110725 set focus back to this form after click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PictureLoop_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub PictureLoop_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    nViewWidthInPixels = PictureLoop.Width
    nViewWidthInMs = m_nLoopEndPosInMs - m_nLoopStartPosInMs
    
    Dim fPixelDurationInMs As Single
    fPixelDurationInMs = nViewWidthInMs / nViewWidthInPixels

    m_nPosInMs = m_nLoopStartPosInMs + (X * fPixelDurationInMs)
    If selectedLoop = "main" Then m_nSelectedPosInMs = m_nPosInMs '!!!
    
    setBottomKnobPosition (m_nPosInMs)
    
    asxCursor.Left = X
    
    
    If Button = 1 Then
        If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then CommandStop_Click
    Else
        CommandPlay_Click
    End If
  
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PictureLoop_MouseDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub asxCursor_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If Button = 1 Then
        If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then CommandStop_Click
    Else
        CommandPlay_Click
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "asxCursor_MouseDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdZoom_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim selStart As Long
    Dim selEnd As Long
    
    Select Case Index
        Case 0
            If m_ZoomRange / 2 < 600 Then Exit Sub
            m_ZoomRange = m_ZoomRange / 2
        Case 1
            If m_ZoomRange >= Amp3Cue.GetSoundDuration(0) Then
                m_ZoomRange = Amp3Cue.GetSoundDuration(0)
            Exit Sub
        End If
    
        m_ZoomRange = m_ZoomRange * 2
    End Select
    
    selStart = m_nSelectedPosInMs - m_ZoomRange
    selEnd = m_nSelectedPosInMs + m_ZoomRange
    
    If selStart < 0 Then selStart = 0
    If selEnd > Amp3Cue.GetSoundDuration(0) Then selEnd = Amp3Cue.GetSoundDuration(0)
    
    Call setWaveformRange(selStart, selEnd)
    
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdZoom_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Function getThisPositionByBottomKnob() As String
On Error GoTo ErrorHandler
    
    Dim thisPosition As Long
    
    thisPosition = (pctBottomKnob.Left * Amp3Cue.GetSoundDuration(0)) / (pctHorizontalScroll.Width * Screen.TwipsPerPixelX)
    getThisPositionByBottomKnob = GetShortMSTime(thisPosition / 1000) '"VIEW: " &

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getThisPositionByBottomKnob: " & Err.Number & "  " & Err.Description)
End Function

Private Sub findThisPositionByBottomKnob()
On Error GoTo ErrorHandler
    
    Dim thisPosition As Long
    
    thisPosition = (pctBottomKnob.Left * Amp3Cue.GetSoundDuration(0)) / (pctHorizontalScroll.Width * Screen.TwipsPerPixelX)
    findThisPositionInWaveformRange (thisPosition)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "findThisPositionByBottomKnob: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub setBottomKnobPosition(selPosition As Long)
On Error GoTo ErrorHandler
    
    Dim newleft As Long
    newleft = (selPosition * pctHorizontalScroll.Width * Screen.TwipsPerPixelX) / Amp3Cue.GetSoundDuration(0)
    newleft = newleft - (pctBottomKnob.Width / 2)
    
    If newleft <= 0 Then newleft = 0
    If newleft >= (pctHorizontalScroll.Width * Screen.TwipsPerPixelX) - pctBottomKnob.Width Then newleft = pctHorizontalScroll.Width * Screen.TwipsPerPixelX - pctBottomKnob.Width

    pctBottomKnob.Left = newleft
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setBottomKnobPosition: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub findThisPositionInWaveformRange(selPosition As Long)
On Error GoTo ErrorHandler
    
    Dim selStart As Long
    Dim selEnd As Long
    
    selStart = selPosition - (nViewWidthInMs / 2)
    selEnd = selPosition + (nViewWidthInMs / 2)
    
    If selStart < 0 Then selStart = 0
    If selEnd > Amp3Cue.GetSoundDuration(0) Then selEnd = Amp3Cue.GetSoundDuration(0)
    
    'Call AdminWriteEditor("selStart: " & selStart)
    
    If (selEnd - selStart) < 10000 Then
        If selStart < 100 Then
            If Amp3Cue.GetSoundDuration(0) > 10000 Then
                selStart = 0
                selEnd = 10000
            Else
                Exit Sub
            End If
        ElseIf selStart >= Amp3Cue.GetSoundDuration(0) - 10000 Then
            selEnd = Amp3Cue.GetSoundDuration(0)
            selStart = selEnd - 10000
        Else
            Exit Sub
        End If
    End If
    
    m_ZoomRange = (selEnd - selStart) / 2
    
    'Call AdminWriteEditor("selPosition: " & selPosition & " " & selEnd - selStart)
    
    m_nPosInMs = selPosition
    m_nSelectedPosInMs = selPosition
    
    Call setWaveformRange(selStart, selEnd)
    
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "findThisPositionInWaveformRange: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub showZoomPositionInSoundSource()
On Error GoTo ErrorHandler
    
'    Dim wDivider As Double
'    Dim selStart As Long
'    Dim selEnd As Long
'
'    If whichCue = "song" Then
'        If ssMSlength = 0 Then Exit Sub
'10        wDivider = ssMSlength / frmSoundSource.fraPFLsound(1).Width
'20        selStart = (m_nLoopStartPosInMs - LOOP_StartCue) / (wDivider * Screen.TwipsPerPixelX)
'30        selEnd = (m_nLoopEndPosInMs - LOOP_StartCue) / (wDivider * Screen.TwipsPerPixelX)
'40        frmSoundSource.shaCueZoom.Left = selStart
'50        If selEnd > selStart Then frmSoundSource.shaCueZoom.Width = selEnd - selStart
'    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "showZoomPositionInSoundSource: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub cmdLoopBack_Click()
On Error GoTo ErrorHandler
    
    Dim newleft As Single
    
    newleft = pctCursor.Left - 2
    
    pctCursor.Move newleft, pctCursor.top
    
    Call adjustLoopPosition(newleft + cursorDiff)
    showLoopValues
    
    
    If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then Call playSoundInRange
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdLoopBack_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdLoopForward_Click()
On Error GoTo ErrorHandler
    
    Dim newleft As Single
    
    newleft = pctCursor.Left + 2
    
    pctCursor.Move newleft, pctCursor.top
    
    Call adjustLoopPosition(newleft + cursorDiff)
    showLoopValues
    
    If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then Call playSoundInRange
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdLoopForward_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub CommandPlay_Click()
On Error GoTo ErrorHandler
    
    selectedLoop = "main"
    
    'Debug.Print m_nPosInMs
    If Amp3Cue.GetPlayerStatus(0) <> SOUND_PLAYING Then trackerAction_CreateCommandAndSendToApplication "TRANSFER_pfl_sta"
    
    offPowerIntro
    Amp3Cue.PlaySoundRange 0, m_nPosInMs, -1
    
    If m_nPosInMs <= LOOP_PowerIntroPos Then
        'Debug.Print "case 1"
        COND_PowerIntroCanPlayFromStart = True
        COND_PowerIntroCanPlayFromMiddle = False
        COND_PowerIntroCanFadeBack = False
        Call Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume))
    ElseIf m_nPosInMs > LOOP_PowerIntroPos And m_nPosInMs < LOOP_PowerIntroPos + LOOP_PowerIntroMSLength Then
        'Debug.Print "case 2 " & m_nPosInMs & " - " & LOOP_PowerIntroPos
        COND_PowerIntroCanPlayFromStart = False
        COND_PowerIntroCanPlayFromMiddle = True
        
        powerIntroOn = True
        Call Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume + LOOP_PowerIntroDuck))
        Call playPowerIntro(LOOP_PowerIntroID, (m_nPosInMs - LOOP_PowerIntroPos) / 1000)
        COND_PowerIntroCanFadeBack = True
    Else
        'Debug.Print "case 3 after"
        COND_PowerIntroCanPlayFromStart = False
        COND_PowerIntroCanPlayFromMiddle = False
        
        Call Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume))
        COND_PowerIntroCanFadeBack = False
    End If
    
    disablePeakNow = False
    
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandPlay_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub CommandStop_Click()
On Error GoTo ErrorHandler
    
    offPowerIntro
    Amp3Cue.StopSound 0
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandStop_Click: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub enableCueEditor()
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableCueEditor: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub closeSound()
On Error GoTo ErrorHandler

    Amp3Cue.closeSound (0)
    Timer1.Enabled = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "closeCueEditor: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub CommandOK_Click()
On Error GoTo ErrorHandler
    
    'MsgBox "whichCue: " & whichCue
    
    If whichCue = "song" Then
        setLoopValuesBackToMetaData_Songs
    ElseIf whichCue = "signal" Then
        setLoopValuesBackToMetaData_Jingles
    End If
    
    Amp3Cue.closeSound (0)
    Timer1.Enabled = False
    
    setCueEditorVisibleLayout False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandOK_Click: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub CommandOK_Browser_Click()
On Error GoTo ErrorHandler
    
    browserForm.setBrowserValuesBack True, False
    
    Amp3Cue.closeSound (0)
    Timer1.Enabled = False
    Me.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandOK_Browser_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub CommandOK_Teaser_Click()
On Error GoTo ErrorHandler
    
    browserForm.setBrowserValuesBack False, True
    
    Amp3Cue.closeSound (0)
    Timer1.Enabled = False
    Me.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandOK_Teaser_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub CommandCancel_Click()
On Error GoTo ErrorHandler
    
    offPowerIntro
    Amp3Cue.StopSound 0
    
    Amp3Cue.closeSound (0)
    Timer1.Enabled = False
    Me.Visible = False
    
    ' if called from metadata
    If CueEditorCalledFrom <> "soundbrowser" Then setCueEditorVisibleLayout False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandCancel_Click: " & Err.Number & "  " & Err.Description)
End Sub

Public Function checkCuePoints() As Boolean
On Error GoTo ErrorHandler
    
    Dim errString As String
    
    If LOOP_Intro > 0 And LOOP_Intro < LOOP_StartCue Then errString = errString & "Az INTRO pont csak a START pont után következhet." & vbNewLine
    
    If LOOP_LoopStart > 0 And LOOP_LoopStart < LOOP_StartCue Then errString = errString & "Az LOOP1 pont csak a START pont után következhet." & vbNewLine
    If LOOP_LoopEnd > 0 And LOOP_LoopEnd < LOOP_StartCue Then errString = errString & "Az LOOP2 pont csak a START pont után következhet." & vbNewLine
    If LOOP_LoopEnd < LOOP_LoopStart Then errString = errString & "Az LOOP2 pont csak a LOOP1 pont után következhet." & vbNewLine
    
    If LOOP_LoopStart > LOOP_Intro Or LOOP_LoopEnd > LOOP_Intro Then errString = errString & "A LOOP pontok a START és INTRO pontok között lehetnek." & vbNewLine
    
    If LOOP_SelStart > 0 And LOOP_SelStart < LOOP_StartCue Then errString = errString & "Az TEASER1 pont csak a START pont után következhet." & vbNewLine
    If LOOP_SelEnd > 0 And LOOP_SelEnd < LOOP_StartCue Then errString = errString & "Az TEASER2 pont csak a START pont után következhet." & vbNewLine
    If LOOP_SelEnd < LOOP_SelStart Then errString = errString & "Az TEASER2 pont csak a TEASER1 pont után következhet." & vbNewLine
    
    If LOOP_TrackEnd < LOOP_FadeOutCue Or LOOP_TrackEnd < LOOP_Outro Then errString = errString & "Az END pont csak a NEXT és FADEOUT pontok után következhet." & vbNewLine
    
    If Len(errString) = 0 Then
        checkCuePoints = True
    Else
        Call MsgBox("Nem megfelelõ CUE pont beállítás: " & vbNewLine & errString, vbCritical, defApplicationName)
        checkCuePoints = False
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkCuePoints: " & Err.Number & "  " & Err.Description)
End Function

Private Sub unHighlightSelectedLoop()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    For i = 0 To 8
        cmdLoopSet(i).backColor = &H8000000F
        cmdLoopPlay(i).backColor = &H8000000F
        cmdLoopDelete(i).backColor = &H8000000F
        'asxLoopName(I).BackColor = &H404040
        'asxLoopName(I).TextColor = &H80000005
        'If I < 9 Then lblLoopPlay(I).Visible = False
    Next i
    
    cmdLoopSet(9).backColor = &H8000000F
    
    cmdPowerIntroSet.backColor = &H8000000F
    cmdLoopPlay(9).backColor = &H8000000F
    cmdPowerIntroDelete.backColor = &H8000000F
    cmdPowerIntroDuckVolumeSet.backColor = &H8000000F
    
    pdpTrackVolume.Enabled = False
    pdpPowerIntroDuckVolume.Enabled = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "unHighlightSelectedLoop: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub hideLoopComponents()
On Error GoTo ErrorHandler

    Dim i As Integer
    
    For i = 0 To 8
        lblLoop(i).Visible = False
        asxLoop(i).Visible = False
        lblLoopPlay(i).Visible = False
    Next i
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "hideLoopComponents: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdLoopSet_Click(Index As Integer)
On Error GoTo ErrorHandler
         
    Dim selPosition As Long
    
    If App.LogMode = 0 Then Debug.Print "cmdLoopSet_Click: " & Index
        
    unHighlightSelectedLoop
    
    If Index < 9 Then
        If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then
            selPosition = Amp3Cue.GetPlaybackTime(0) '   Amp3Cue.GetCurrentPos(0)
            Amp3Cue.StopSound (0)
        Else
            selPosition = m_nPosInMs
        End If
    End If
    
    
    Select Case Index
        Case 0
            selectedLoop = "startcue"
            If LOOP_StartCue = 0 Then LOOP_StartCue = selPosition
        Case 1
            selectedLoop = "intro"
            If LOOP_Intro = 0 Then
                If selPosition > LOOP_StartCue Then
                    LOOP_Intro = selPosition
                Else
                    LOOP_Intro = LOOP_StartCue + 1000
                End If
            End If
        Case 2
            selectedLoop = "loopstart"
            If LOOP_LoopStart = 0 Then
                If selPosition > LOOP_StartCue Then
                    LOOP_LoopStart = selPosition
                Else
                    LOOP_LoopStart = LOOP_StartCue + 1000
                End If
            End If
        Case 3
            selectedLoop = "loopend"
            If LOOP_LoopEnd = 0 Then
                If selPosition > LOOP_LoopStart Then
                    LOOP_LoopEnd = selPosition
                Else
                    LOOP_LoopEnd = LOOP_LoopStart + 1000
                End If
            End If
        Case 4
            selectedLoop = "selstart"
            If LOOP_SelStart = 0 Then
                LOOP_SelStart = selPosition
            End If
        Case 5
            'Me.Caption = selectedLoop
            selectedLoop = "selend"
            If LOOP_SelEnd = 0 Then
                If selPosition > LOOP_SelStart Then
                    LOOP_SelEnd = selPosition
                Else
                    LOOP_SelEnd = LOOP_SelStart + 1000
                End If
            End If
        Case 6
            selectedLoop = "nextstart"
            If LOOP_Outro = LOOP_TrackEnd Then
                If selPosition > 0 Then LOOP_Outro = selPosition
            End If
        Case 7
            selectedLoop = "fadeout"
            If LOOP_FadeOutCue = LOOP_TrackEnd Then
                If selPosition > 0 Then LOOP_FadeOutCue = selPosition
            End If
        Case 8
            selectedLoop = "trackend"
        Case 9
            selectedLoop = "volume"
    End Select
    
    showLoopValues
    
     
    If Index < 9 Then
        lblLoopPlay(Index).Visible = True
        playSoundInRange
        cmdLoopSet(Index).backColor = lblLoop(Index).backColor
        cmdLoopPlay(Index).backColor = lblLoop(Index).backColor
        cmdLoopDelete(Index).backColor = lblLoop(Index).backColor
        'asxLoopName(index).BackColor = lblLoop(index).BackColor
        'asxLoopName(index).TextColor = lblLoop(index).TextColor
    Else
        cmdLoopSet(Index).backColor = &HC000&
        cmdLoopPlay(Index).backColor = &H8000000F
        'cmdLoopDelete(index).BackColor = &H8000000F
        '&H0000C000&
        pdpTrackVolume.Enabled = True
        'asxLoopName(index).BackColor = vbWhite
        'asxLoopName(index).TextColor = vbBlack
    End If
    
    disablePeakNow = True
    LevelMeter1.Level = 4
    LevelMeter2.Level = 4
    
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdLoopSet_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub initPowerIntro()
On Error GoTo ErrorHandler
    
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initPowerIntro: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdPowerIntroSet_Click()
On Error GoTo ErrorHandler
    
    unHighlightSelectedLoop
    cmdPowerIntroSet.backColor = &H40C0&
    cmdLoopPlay(9).backColor = &H40C0&
    cmdPowerIntroDelete.backColor = &H40C0&
    
    'frmSoundSource.selectedForSignalDatabase = "powerintro"
    'frmDatabaseSignal.Show

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdPowerIntroSet_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdPowerIntroDuckVolumeSet_Click()
On Error GoTo ErrorHandler
    
    unHighlightSelectedLoop
    cmdPowerIntroDuckVolumeSet.backColor = &H40C0&
    pdpPowerIntroDuckVolume.Enabled = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdPowerIntroDuckVolumeSet_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdPowerIntroDelete_Click()
On Error GoTo ErrorHandler
    
    Dim ans As Integer
          
    If LOOP_PowerIntroMSLength = 0 Then Exit Sub
    
    ans = MsgBox("Biztos törli a power intro-t?", vbOKCancel + vbQuestion, defApplicationName) 'sysCaptions_editor_question(15)"Biztos törli a power intro-t?"
        
    If ans = vbOK Then
        'asxPowerIntroTitle.Caption = ""
        fraPowerIntro.Visible = False
        LOOP_PowerIntroID = 0
        LOOP_PowerIntroMSLength = 0
        LOOP_PowerIntroPos = 0
        LOOP_PowerIntroTitle = ""
        
        setPowerIntroVisible (False)
        moveFormElements
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdPowerIntroDelete_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub playSoundInRange()
On Error GoTo ErrorHandler
    
    Dim lngStartPos As Long
    Dim lngEndPos As Long
    
    If Amp3Cue.GetPlayerStatus(0) = SOUND_STOPPED Then trackerAction_CreateCommandAndSendToApplication "TRANSFER_pfl_sta"
    
    'Debug.Print "playSoundInRange: " & selectedLoop
    
    With Amp3Cue
        Select Case selectedLoop
            Case "startcue"
                m_nSelectedPosInMs = LOOP_StartCue
                lngStartPos = LOOP_StartCue
                lngEndPos = LOOP_StartCue + 100
                
                'If App.LogMode = 0 Then Debug.Print "playSoundInRange: " & LOOP_StartCue

                
            Case "intro"
                m_nSelectedPosInMs = LOOP_Intro
                lngStartPos = LOOP_Intro
                lngEndPos = LOOP_Intro + 100
            Case "loopstart"
                m_nSelectedPosInMs = LOOP_LoopStart
                lngStartPos = LOOP_LoopStart
                lngEndPos = LOOP_LoopStart + 100
            Case "loopend"
                m_nSelectedPosInMs = LOOP_LoopEnd
                lngStartPos = LOOP_LoopEnd
                lngEndPos = LOOP_LoopEnd + 100
            Case "selstart"
                m_nSelectedPosInMs = LOOP_SelStart
                lngStartPos = LOOP_SelStart
                lngEndPos = LOOP_SelStart + 100
            Case "selend"
                m_nSelectedPosInMs = LOOP_SelEnd
                lngStartPos = LOOP_SelEnd
                lngEndPos = LOOP_SelEnd + 100
            Case "nextstart"
                m_nSelectedPosInMs = LOOP_Outro
                lngStartPos = LOOP_Outro
                lngEndPos = LOOP_Outro + 100
            Case "fadeout"
                m_nSelectedPosInMs = LOOP_FadeOutCue
                lngStartPos = LOOP_FadeOutCue
                lngEndPos = LOOP_FadeOutCue + 100
            Case "trackend"
                m_nSelectedPosInMs = LOOP_TrackEnd
                lngStartPos = LOOP_TrackEnd
                lngEndPos = LOOP_TrackEnd + 100
            Case "main"
                m_nSelectedPosInMs = m_nPosInMs
                .PlaySoundRange 0, m_nPosInMs, -1
        End Select
        
        If selectedLoop <> "main" Then
            'If App.LogMode = 0 Then Debug.Print "PlaySoundRangeLoop: " & lngStartPos & " " & lngEndPos & " " & Amp3Cue.GetSoundDuration(0)
            .PlaySoundRangeLoop 0, lngStartPos, lngEndPos + 100, -1
        End If
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playSoundInRange: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cmdLoopPlay_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    With Amp3Cue
        Call .SetPlayerVolume(0, SetVolume(LOOP_IntVolume))
        
        Select Case Index
            Case 0
                m_nSelectedPosInMs = LOOP_StartCue
                Amp3Cue.PlaySoundRange 0, LOOP_StartCue, -1
                'If App.LogMode = 0 Then Debug.Print "cmdLoopPlay_Click: " & LOOP_StartCue
                
            Case 1
                .PlaySoundRange 0, LOOP_Intro, -1
            Case 2
                m_nSelectedPosInMs = LOOP_LoopStart
                If LOOP_LoopEnd > LOOP_LoopStart Then
                    .PlaySoundRangeLoop 0, LOOP_LoopStart, LOOP_LoopEnd, -1
                Else
                    .PlaySoundRange 0, LOOP_LoopStart, -1
                End If
            Case 3
                m_nSelectedPosInMs = LOOP_LoopEnd
                .PlaySoundRange 0, LOOP_LoopEnd, -1
            Case 4
                m_nSelectedPosInMs = LOOP_SelStart
                If LOOP_SelEnd > LOOP_SelStart Then
                    .PlaySoundRange 0, LOOP_SelStart, LOOP_SelEnd
                Else
                    .PlaySoundRange 0, LOOP_SelStart, -1
                End If
            Case 5
                m_nSelectedPosInMs = LOOP_SelEnd
                .PlaySoundRange 0, LOOP_SelEnd, -1
            Case 6
                m_nSelectedPosInMs = LOOP_Outro
                .PlaySoundRange 0, LOOP_Outro, -1
            Case 7
                m_nSelectedPosInMs = LOOP_FadeOutCue
                .PlaySoundRange 0, LOOP_FadeOutCue, -1
            Case 8
                m_nSelectedPosInMs = LOOP_TrackEnd
                .PlaySoundRange 0, LOOP_TrackEnd, -1
            
            Case 9
                If LOOP_PowerIntroMSLength > 0 Then
                    m_nSelectedPosInMs = LOOP_PowerIntroPos
                    .PlaySoundRange 0, LOOP_PowerIntroPos, -1
                    COND_PowerIntroCanPlayFromStart = False
                    Call playPowerIntro(LOOP_PowerIntroID, 0) 'LOOP_PowerIntroPos / 1000)
                    Call .SetPlayerVolume(0, SetVolume(LOOP_IntVolume + LOOP_PowerIntroDuck))
                    COND_PowerIntroCanFadeBack = True
                    'Debug.Print "" & LOOP_IntVolume + LOOP_PowerIntroDuck & " " & SetVolume(LOOP_IntVolume + LOOP_PowerIntroDuck)
                End If
        End Select
    End With
    
    disablePeakNow = False
    
    selectedLoop = "main"
    unHighlightSelectedLoop
    
    pctSpaceLoop.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdLoopPlay_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub lblLoopPlay_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Call cmdLoopPlay_Click(Index)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "lblLoopPlay_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub pdpTrackVolume_Change()
On Error GoTo ErrorHandler
    
    LOOP_IntVolume = pdpTrackVolume.value
    LOOP_Volume = SetVolume(LOOP_IntVolume)
    asxTrackvolume(9).Caption = LOOP_IntVolume & " dB"
    
    Call Amp3Cue.SetPlayerVolume(0, LOOP_Volume)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "pdpTrackVolume_Change: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub pdpPowerIntroDuckVolume_Change()
On Error GoTo ErrorHandler
    
    LOOP_PowerIntroDuck = pdpPowerIntroDuckVolume.value
    asxPowerIntroDuckVolume.Caption = LOOP_PowerIntroDuck & " dB"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "pdpPowerIntroDuckVolume_Change: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub cmdLoopDelete_Click(Index As Integer)
10    On Error GoTo ErrorHandler
          
          Dim ans As Integer
          
          offPowerIntro
          Amp3Cue.StopSound 0
          pctSpaceLoop.SetFocus
          
20        If Index < 8 Then ans = MsgBox("Biztos törli a " & UCase(asxLoopName(Index).Caption) & " pontot?", vbOKCancel + vbQuestion, defApplicationName) 'sysCaptions_editor_question(16) sysCaptions_editor_question(17)"Biztos törli a ", " pontot?"
          
30        If ans = vbOK Then
40            Select Case Index
                  Case 0
50                    LOOP_StartCue = 0
60                Case 1
70                    LOOP_Intro = 0
80                Case 2
90                    LOOP_LoopStart = 0
100               Case 3
110                   LOOP_LoopEnd = 0
120               Case 4
130                   LOOP_SelStart = 0
140               Case 5
150                   LOOP_SelEnd = 0
160               Case 6
170                   LOOP_Outro = LOOP_TrackEnd
180               Case 7
190                   LOOP_FadeOutCue = LOOP_TrackEnd
200               Case 8
                      
210           End Select
220       End If
            
            showLoopValues
          
230   Exit Sub
ErrorHandler:
240       Call ErrorLogWrite("ERR", "cmdLoopDelete_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub pctMoveElement_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    element_down_X(1) = X
    elementDown(1) = True
End Sub

Private Sub pctMoveElement_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim newLeft1 As Single
    
    If elementDown(1) = False Then Exit Sub
    
    
    newLeft1 = pctMoveElement.Left - element_down_X(1) + X
    pctMoveElement.Move newLeft1
End Sub

Private Sub pctMoveElement_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    elementDown(1) = False
End Sub

'Private Sub Pictureloop_Paint()
'On Error GoTo ErrorHandler
'
'    'Me.Caption = "Pictureloop_Paint: " & Now 'PictureLoop.AutoRedraw & " " & PictureLoop.ClipControls
'    'MMS_DrawWaveform
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Pictureloop_Paint: " & Err.Number & "  " & Err.Description)
'End Sub

Private Sub MMS_DrawWaveform()
On Error GoTo ErrorHandler
    
    Dim hControlDC As Long
    
    If m_nTotalWavePeaks = 0 Then
        Exit Sub
    End If
    
    With PictureLoop
        .Visible = False
        .AutoRedraw = True
        .Cls
        hControlDC = .hdc

        Amp3Cue.Waveform.BitmapViewDrawToHdc 0, hControlDC, 0, 0, _
                                .ScaleWidth, .ScaleHeight, _
                                STEREO_MODE_CHANNELS_MIXED, BOOL_FALSE, BOOL_FALSE, _
                                m_nLoopStartPosInMs, m_nLoopEndPosInMs

        .AutoRedraw = False
        .Visible = True
    End With
    
'    ' draw bitmap using double buffering to avoid flickers
'    Dim hScreenDC As Long
'    Dim hSourceDC As Long
'    Dim hDestinationDC As Long
'
'    Dim hDestinationBmp As Long
'    Dim hPrevSourceBmp As Long
'    Dim hPrevDestBmp As Long
'
'    hScreenDC = GetDC(0)
'    hSourceDC = CreateCompatibleDC(hScreenDC)
'    hDestinationDC = CreateCompatibleDC(hScreenDC)
'
'    hDestinationBmp = CreateCompatibleBitmap(hScreenDC, nWidth, nHeight)
'    hPrevSourceBmp = SelectObject(hSourceDC, hBitmap)
'    hPrevDestBmp = SelectObject(hDestinationDC, hDestinationBmp)
'
'    BitBlt hDestinationDC, 0, 0, nWidth, nHeight, hSourceDC, m_nLoopStartPosInMs, m_nLoopEndPosInMs, vbSrcCopy
'    BitBlt hControlDC, 0, 0, nWidth, nHeight, hDestinationDC, m_nLoopStartPosInMs, m_nLoopEndPosInMs, vbSrcCopy
'
'    SelectObject hSourceDC, hPrevSourceBmp
'    SelectObject hDestinationDC, hPrevDestBmp
'
'    DeleteObject hDestinationBmp
'
'    DeleteDC hDestinationDC
'    DeleteDC hSourceDC
'    ReleaseDC 0, hScreenDC
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "MMS_DrawWaveform: " & Err.Number & "  " & Err.Description)
End Sub


Private Sub Timer1_Timer()
On Error GoTo ErrorHandler
     
    Dim adminString As String
    
    If soundLoaded = False Then Exit Sub
    
    
    
    If cursorDown = False Then
        setCursorPointPosition
    End If
    
    ' this part is as much hardcoded!:)
    If m_nPosInMs < 0 Then m_nPosInMs = 0
    If m_nSelectedPosInMs < 0 Then m_nSelectedPosInMs = 0
    
    'If allowNewStuffs = True Then frm42MetaData.Caption = "LOOP_TrackEnd: " & LOOP_TrackEnd & " LOOP_FadeOutCue: " & LOOP_FadeOutCue & " LOOP_FadeOut: " & LOOP_FadeOut
    
   ' Debug.Print m_nLoopEndPosInMs - m_nLoopStartPosInMs
'   If adminUser = True Then
'        Me.Caption = "Timer1_Timer LOOP_TrackEnd: " & LOOP_TrackEnd & " LOOP_Total: " & LOOP_Total & " LOOP_Outro: " & LOOP_Outro & " LOOP_FadeOutCue: " & LOOP_FadeOutCue
'   End If
   
   
    
''    If adminUser = True Then
''        'adminString = "mms: " & Amp3Cue.GetSoundDuration(0) & " " & GetSoundMSLength2(LOOP_File)
''        'adminString = frmSoundSource.songEdit & " " & frmSoundSource.songAddNew & " " & frmSoundSource.signalEdit & " " & frmSoundSource.signalAddNew
''        'txtAdmin.text = adminString
''        txtAdmin.text = whichCue
''        txtAdmin.Visible = True
''    End If

    
'    adminString = "cursorDown: " & cursorDown & vbNewLine
'    adminString = adminString & "LOOP_StartCue " & LOOP_StartCue & vbNewLine
'    adminString = adminString & "LOOP_Intro " & LOOP_Intro & vbNewLine
'    adminString = adminString & "LOOP_LoopStart " & LOOP_LoopStart & vbNewLine
'    adminString = adminString & "LOOP_LoopEnd " & LOOP_LoopEnd & vbNewLine
'    adminString = adminString & "LOOP_SelStart " & LOOP_SelStart & vbNewLine
'    adminString = adminString & "LOOP_SelEnd " & LOOP_SelEnd & vbNewLine
'    adminString = adminString & "LOOP_Length " & LOOP_Length & vbNewLine
'    adminString = adminString & "LOOP_File " & LOOP_File & vbNewLine
'    adminString = adminString & "LOOP_Title " & LOOP_Title & vbNewLine
'    adminString = adminString & "LOOP_IntVolume " & LOOP_IntVolume & vbNewLine
'    adminString = adminString & "LOOP_Volume " & LOOP_Volume & vbNewLine
'    adminString = adminString & "LOOP_TrackEnd " & LOOP_TrackEnd & vbNewLine
'    adminString = adminString & "LOOP_Outro " & LOOP_Outro & vbNewLine
'    adminString = adminString & "LOOP_FadeOutCue " & LOOP_FadeOutCue & vbNewLine
'    adminString = adminString & "LOOP_FadeOut " & LOOP_FadeOut
'
'
'    Text1.text = adminString
     
    If Amp3Cue.GetPlayerStatus(0) <> SOUND_PLAYING Then
        asxPosition.Visible = False
        Exit Sub
    End If
    
    ' get the actual playback position
    Dim nCurrPositionInMs As Long
    nCurrPositionInMs = Amp3Cue.GetPlaybackTime(0) 'Amp3Cue.GetCurrentPos(0)
    
    'frm42SoundBrowser.Caption = Amp3Cue.GetPlaybackTime(0)      'Amp3Cue.GetPlaybackTimeString(0, BOOL_FALSE, BOOL_FALSE)
    
    'nCurrPositionInMsPublic = nCurrPositionInMs
    
    If LOOP_PowerIntroMSLength > 0 Then
        If COND_PowerIntroCanPlayFromStart = True Then
            If powerIntroOn = False Then
                If nCurrPositionInMs >= LOOP_PowerIntroPos Then
                    COND_PowerIntroCanPlayFromStart = False
                    'Call Amp3Cue.SetPlayerVolume(0, SetVolume(-10))
                    Call Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume + LOOP_PowerIntroDuck))
                    powerIntroOn = True
                    COND_PowerIntroCanFadeBack = True
                    Call playPowerIntro(LOOP_PowerIntroID, 0) 'LOOP_PowerIntroPos / 1000)
                End If
            End If
        End If
        
        If COND_PowerIntroCanFadeBack = True Then
            If nCurrPositionInMs >= (LOOP_PowerIntroPos + LOOP_PowerIntroMSLength) Then
                'Debug.Print "IntroCanFadeBack arrived"
                COND_PowerIntroCanFadeBack = False
                Call Amp3Cue.SetPlayerVolume(0, SetVolume(LOOP_IntVolume))
            End If
        End If
    End If
    
    Call placeThisComponentOnPosition(asxPosition, nCurrPositionInMs)
    asxPosition.Visible = True
   
    
    'Text1.text = m_nZoomLoopCurrentPosInPixels & " " & m_ZoomRange

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Timer1_Timer: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
On Error GoTo ErrorHandler

    On Error Resume Next
    
    If Rotation > 0 Then
        cmdZoom_Click (0)
    Else
        cmdZoom_Click (1)
    End If
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frmCue editor MouseScroll: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub setLoopLayout(calledFrom As String)
On Error GoTo ErrorHandler
    
    Dim sRow As Integer
    Dim enabledColor As Long
    Dim disabledColor As Long
    
    enabledColor = &H80000005
    disabledColor = &HC0C0C0

    If whichCue <> "song" Then
        
        ' startcue
        If calledFrom <> "soundbrowser" Then
            canShow_StartCue = False
            
            cmdLoopSet(0).Visible = False
            cmdLoopPlay(0).Visible = False
            cmdLoopDelete(0).Visible = False
            asxLoopPosition(0).TextColor = disabledColor
        Else
            canShow_StartCue = True
            
            cmdLoopSet(0).Visible = True
            cmdLoopPlay(0).Visible = True
            cmdLoopDelete(0).Visible = True
            asxLoopPosition(0).TextColor = enabledColor
        End If
        
        ' intro
        If whichCue = "signal" Then
            cmdLoopSet(1).Visible = True
            cmdLoopPlay(1).Visible = True
            cmdLoopDelete(1).Visible = True
            asxLoopPosition(1).TextColor = enabledColor
        Else
            cmdLoopSet(1).Visible = False
            cmdLoopPlay(1).Visible = False
            cmdLoopDelete(1).Visible = False
            asxLoopPosition(1).TextColor = disabledColor
        End If
            
        For sRow = 2 To 5
            cmdLoopSet(sRow).Visible = False
            cmdLoopPlay(sRow).Visible = False
            cmdLoopDelete(sRow).Visible = False
            asxLoopPosition(sRow).TextColor = disabledColor
        Next sRow
        
        ' next, fadeout
        canShow_NextCue = True
        canShow_FadeCue = True
        
        cmdLoopSet(6).Visible = True
        cmdLoopPlay(6).Visible = True
        cmdLoopDelete(6).Visible = True
        
        asxLoopPosition(6).TextColor = enabledColor
        asxLoop(6).Visible = True
        lblLoop(6).Visible = True
        
        
        cmdLoopSet(7).Visible = True
        cmdLoopPlay(7).Visible = True
        cmdLoopDelete(7).Visible = True
        asxLoopPosition(7).TextColor = enabledColor
        asxLoop(7).Visible = True
        lblLoop(7).Visible = True
        
        
        If calledFrom <> "soundbrowser" Then
            canShow_EndCue = False
            
            cmdLoopSet(8).Visible = False
            cmdLoopPlay(8).Visible = False
            cmdLoopDelete(8).Visible = False
            asxLoopPosition(8).TextColor = disabledColor
            asxLoop(8).Visible = False
            lblLoop(8).Visible = False
        Else
            canShow_EndCue = True
            
            cmdLoopSet(8).Visible = True
            cmdLoopPlay(8).Visible = True
            cmdLoopDelete(8).Visible = True
            asxLoopPosition(8).TextColor = enabledColor
            asxLoop(8).Visible = True
            lblLoop(8).Visible = True
        End If
        
        
        
        asxPowerIntroName.Visible = False
        asxPowerIntro.Visible = False
        cmdPowerIntroSet.Visible = False
        cmdLoopPlay(9).Visible = False
        cmdPowerIntroDelete.Visible = False
        
        asxPowerIntroDuck.Visible = False
        asxPowerIntroDuckVolume.Visible = False
        cmdPowerIntroDuckVolumeSet.Visible = False
        pdpPowerIntroDuckVolume.Visible = False
    Else
        canShow_StartCue = True
        
        For sRow = 0 To 5
            cmdLoopSet(sRow).Visible = True
            cmdLoopPlay(sRow).Visible = True
            cmdLoopDelete(sRow).Visible = True
            asxLoopPosition(sRow).TextColor = enabledColor
        Next sRow
        
        canShow_NextCue = True
        canShow_FadeCue = True
        canShow_EndCue = True
        
        cmdLoopSet(8).Visible = True
        cmdLoopPlay(8).Visible = True
        cmdLoopDelete(8).Visible = True
        asxLoopPosition(8).TextColor = enabledColor
        asxLoop(8).Visible = True
        lblLoop(8).Visible = True
        
        asxPowerIntroName.Visible = True
        asxPowerIntro.Visible = True
        cmdPowerIntroSet.Visible = True
        cmdLoopPlay(9).Visible = True
        cmdPowerIntroDelete.Visible = True
        
        asxPowerIntroDuck.Visible = True
        asxPowerIntroDuckVolume.Visible = True
        cmdPowerIntroDuckVolumeSet.Visible = True
        pdpPowerIntroDuckVolume.Visible = True
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor load: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPowerIntroVisible(setVisible As Boolean)
On Error GoTo ErrorHandler
    
    blnPowerIntroIsVisible = setVisible
    
    If setVisible = False Then
        pctPowerIntroHolder.Visible = False
        
        lblPowerIntroInfo.Caption = ""
        asxPowerIntroDuckVolume.Caption = 0 & " dB"
        pdpPowerIntroDuckVolume.value = 0
    Else
        pctPowerIntroHolder.Visible = True
        
        lblPowerIntroInfo.Caption = "Power intro: " & vbNewLine & LOOP_PowerIntroTitle
        asxPowerIntroDuckVolume.Caption = LOOP_PowerIntroDuck & " dB"
        pdpPowerIntroDuckVolume.value = LOOP_PowerIntroDuck
        
        Call readPeekFilePowerIntro
    End If
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPowerIntroVisible: " & Err.Number & "  " & Err.Description)
End Sub

'CommandOK.top = pctPeekHolder.Height - (CommandPlay.Height + 100)
'    CommandOK_Browser.top = CommandOK.top
'    CommandOK_Teaser.top = CommandOK.top

Public Sub setCueEditorLayoutAfterLoad(widthValue As Single, leftValue As Single, topValue As Single)
10    On Error GoTo ErrorHandler
          
          Dim calculatedWidth As Single
          
          
50        If CueEditorCalledFrom = "soundbrowser" Then
60            Me.BorderStyle = 2
70            Me.Caption = Me.Caption
              
80            CueEditorNonClientHeight = NonClinetHeight_CueEditor
              
90            calculatedWidth = widthValue
100           If calculatedWidth > 18000 Then calculatedWidth = 18000
              
110           Me.Width = calculatedWidth
120           Me.top = topValue
130           Me.Left = leftValue
              
140           CommandOK.Visible = False
150           CommandOK_Browser.Visible = True: CommandOK_Browser.Width = 1095
160           CommandOK_Teaser.Visible = True: CommandOK_Teaser.Width = 1095
              
170       Else
180           Me.BorderStyle = 0
190           Me.Caption = Me.Caption
200           CueEditorNonClientHeight = 0
              
210           CommandOK.Visible = True
220           CommandOK_Browser.Visible = False
230           CommandOK_Teaser.Visible = False
              
240           CommandOK.Width = 2295
250       End If
          
260   Exit Sub
ErrorHandler:
270       Call ErrorLogWrite("ERR", "setCueEditorLayoutAfterLoad: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub moveFormElements()
On Error GoTo ErrorHandler
    
    Dim bottomButtonsTop As Single
    Dim i As Integer
    
    If CueEditorCalledFrom = "soundbrowser" Then
        If Me.Height > 7000 Then Me.Height = 7000
        If Me.Height < 4770 Then Me.Height = 4770
        If Me.Width < 7400 Then Me.Width = 7400
    'Else
        'me. 4770
    End If
    
    pctSpaceLoop.Width = Me.Width / Screen.TwipsPerPixelX
    pctSpaceLoop.Height = (Me.Height / Screen.TwipsPerPixelY) - CueEditorNonClientHeight
    
    If blnPowerIntroIsVisible = False Then
        PictureLoop.Height = pctSpaceLoop.Height - 82
    Else
        PictureLoop.Height = pctSpaceLoop.Height - (74 + 36)
    End If
    
    'Debug.Print Me.width / Screen.TwipsPerPixelX; " " & pctSpaceLoop.width
    
    bottomButtonsTop = pctSpaceLoop.Height - 38
    fraMask.Height = pctSpaceLoop.Height
    
    pctPeekHolder.Height = fraMask.Height * Screen.TwipsPerPixelY
    LevelMeter1.Height = fraMask.Height - 14
    LevelMeter2.Height = LevelMeter1.Height
    
    commandPlay.top = pctPeekHolder.Height - (commandPlay.Height + 540)
    CommandStop.top = commandPlay.top
    CommandCancel.top = commandPlay.top
    
    CommandOK.top = pctPeekHolder.Height - (commandPlay.Height + 100)
    CommandOK_Browser.top = CommandOK.top
    CommandOK_Teaser.top = CommandOK.top
    
    fraMask.Left = pctSpaceLoop.Width - fraMask.Width
    PictureLoop.Width = fraMask.Left - 10
    pctTop.Width = PictureLoop.Width
    pctHorizontalScroll.Width = PictureLoop.Width
    pctPowerIntroHolder.Width = PictureLoop.Width
    cmdLoopForward.Left = pctHorizontalScroll.Left + pctHorizontalScroll.Width - cmdLoopForward.Width
    asxCursorPosition(1).Left = cmdLoopForward.Left - asxCursorPosition(1).Width - 5
    cmdLoopBack.Left = asxCursorPosition(1).Left - cmdLoopBack.Width - 5
    
    pgbLoadingLoop.Left = (PictureLoop.Width / 2) - (pgbLoadingLoop.Width / 2)
    pgbLoadingLoop.top = (PictureLoop.Height / 2) - (pgbLoadingLoop.Height / 2)
    
    
    pctHorizontalScroll.top = bottomButtonsTop - 16
    
    ' bottom buttons
    bottomButtonsTop = bottomButtonsTop
    asxViewStart.top = bottomButtonsTop
    asxViewEnd.top = bottomButtonsTop
    asxSelectedView.top = bottomButtonsTop
    cmdZoom(0).top = bottomButtonsTop
    cmdZoom(1).top = bottomButtonsTop
    cmdLoopBack.top = bottomButtonsTop
    asxCursorPosition(1).top = bottomButtonsTop
    cmdLoopForward.top = bottomButtonsTop
    
    
    
    
    For i = 0 To 8
        asxLoop(i).Height = PictureLoop.Height
    Next i
    
    asxCursor.Height = PictureLoop.Height
    asxPosition.Height = PictureLoop.Height
    
    setActualWaveformRange
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor moveFormElements: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Resize()
On Error GoTo ErrorHandler
    
'    If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then
'        CommandStop_Click
'    End If
    
    If Me.Visible = True Then moveFormElements

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor resize: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub disableCueEditorTimers()
On Error GoTo ErrorHandler

    Amp3Cue.closeSound (0)
    Timer1.Enabled = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor disableCueEditorTimers: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrorHandler
    
    Amp3Cue.closeSound (0)
    Timer1.Enabled = False
    'Me.Visible = False
    
    'Unload Me
    'Set frm42NetCueEditor = Nothing
    
    'Cancel = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor Form_QueryUnload: " & Err.Number & "  " & Err.Description)
End Sub



Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    'Call EnableCloseButton(Me.hwnd, False)
    'Set Me.Icon = frmMainForm.Icon
    
    
    
    
    
    
    Picture1.Visible = False
    
    ' set form's units in pixels
    Me.ScaleMode = 3
    
    With Amp3Cue
    
        ' init the control
        .InitDJSystem 1, Me.hWnd, 0, 0, 0, 0
        .SetAutomaticBPM BOOL_FALSE
        
        'MsgBox defDisableCueEditorPeak
    
        ' create the embedded VU-Meter
        
        If defDisableCueEditorPeak = 0 Then
            .VUMeter.Create 0, Picture1.hWnd
            .VUMeter.Show 0, BOOL_TRUE
        End If
        
        ' set the color for the waveform
        .Waveform.ColorLine(0) = vbGreen 'RGB(255, 255, 0)
        
        '.BufferUpdateTime = 100
    End With
    
    
    
    'Me.Width = frmSoundSource.Width
    'Me.top = frmSoundSource.top + frmSoundSource.Height
    'Me.Left = frmSoundSource.Left
    PictureLoop.ZOrder 0
    
    
   
    
    lblLoop(0).ZOrder 0
    lblLoop(1).ZOrder 0
    lblLoop(2).ZOrder 0
    lblLoop(3).ZOrder 0
    lblLoop(4).ZOrder 0
    lblLoop(5).ZOrder 0
    lblLoop(6).ZOrder 0
    lblLoop(7).ZOrder 0
    lblLoop(8).ZOrder 0
    
    pctCursor.ZOrder 0
    
    cursorDiff = 7
    
    moveFormElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor load: " & Err.Number & "  " & Err.Description)
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case vbKeyLeft
            cmdLoopBack_Click
        Case vbKeyRight
            cmdLoopForward_Click
        Case vbKeyUp
            cmdZoom_Click (0)
        Case vbKeyDown
            cmdZoom_Click (1)
        Case vbKeySpace
            If Amp3Cue.GetPlayerStatus(0) = SOUND_PLAYING Then
                offPowerIntro
                CommandStop_Click
            Else
                offPowerIntro
                CommandPlay_Click
            End If
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_KeyDown: " & Err.Number & "  " & Err.Description)
End Sub


Private Sub Form_Activate()
On Error GoTo ErrorHandler
    
    If App.LogMode = 0 Then Exit Sub
    
    Call WheelUnHook
    If defScrollable = 1 Then
        Call WheelHook(Me)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Cue editor Form_Activate: " & Err.Number & "  " & Err.Description)
End Sub
