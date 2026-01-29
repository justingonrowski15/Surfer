VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Object = "{79480F84-9FA9-4FB0-9680-0A119244B50D}#1.0#0"; "asoedmms.ocx"
Object = "{3E2E5A60-5763-11D5-A29B-F938E4C62136}#10.5#0"; "levelm.ocx"
Object = "{27123249-919A-4812-9B63-E31EA49D3E38}#3.0#0"; "asrecmms.ocx"
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmReceditor 
   BorderStyle     =   0  'None
   Caption         =   "RecEditor"
   ClientHeight    =   11430
   ClientLeft      =   45
   ClientTop       =   7140
   ClientWidth     =   15990
   ClipControls    =   0   'False
   Icon            =   "frmReceditor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   762
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1066
   WhatsThisHelp   =   -1  'True
   Begin VB.PictureBox staMainFormInfos 
      Align           =   2  'Align Bottom
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   330
      Left            =   0
      ScaleHeight     =   22
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1066
      TabIndex        =   5
      Top             =   10950
      Width           =   15990
      Begin AIFCmp1.asxLabel asxRemoteRadio 
         Height          =   240
         Left            =   13200
         TabIndex        =   51
         Top             =   45
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   423
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   65535
         Caption         =   "RADIO"
         BackColor       =   8421504
         Alignment       =   2
         UseMnemonic     =   -1  'True
         MouseIcon       =   "frmReceditor.frx":076A
      End
      Begin VB.Timer tmrReduceToRange 
         Interval        =   1000
         Left            =   12360
         Top             =   120
      End
      Begin VB.Timer tmrTeasers 
         Enabled         =   0   'False
         Interval        =   2000
         Left            =   11880
         Top             =   -120
      End
      Begin AIFCmp1.asxLabel asxEditCondition 
         Height          =   200
         Left            =   11160
         TabIndex        =   6
         Top             =   60
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   344
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   12648447
         Caption         =   ""
         BackColor       =   4210752
         UseMnemonic     =   -1  'True
         MouseIcon       =   "frmReceditor.frx":0A84
      End
      Begin MSComDlg.CommonDialog dlgCommonDialog 
         Left            =   11160
         Top             =   120
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin AIFCmp1.asxPanel lblStatusInfo 
         Height          =   285
         Left            =   120
         Top             =   30
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   503
         BorderStyle     =   0
         BackColor       =   4210752
         Caption         =   "       Admin user"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   14737632
         CaptionAlignment=   3
         Begin AIFCmp1.asxPowerButton cmdPlaylistTop 
            Height          =   240
            Index           =   5
            Left            =   20
            TabIndex        =   7
            Top             =   20
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   423
            FocusStyle      =   2
            HighlightColor  =   -2147483636
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":0D9E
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
      Begin AIFCmp1.asxPanel asxStatusEditor 
         Height          =   285
         Left            =   2880
         Top             =   30
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   503
         BorderStyle     =   0
         BackColor       =   4210752
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16776960
      End
      Begin AIFCmp1.asxPanel asxStatusInfo 
         Height          =   285
         Index           =   1
         Left            =   15000
         Top             =   30
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   503
         BorderStyle     =   0
         BackColor       =   16512
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxToolButton btnConnMode 
         Height          =   135
         Index           =   1
         Left            =   15465
         Top             =   180
         Width           =   420
         _ExtentX        =   741
         _ExtentY        =   238
         BorderStyle     =   0
         Caption         =   "intern"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxToolButton btnConnMode 
         Height          =   165
         Index           =   0
         Left            =   15465
         Top             =   15
         Width           =   420
         _ExtentX        =   741
         _ExtentY        =   291
         BorderStyle     =   0
         Caption         =   "local"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin CCRProgressBar6.ccrpProgressBar pgbVoiceEditor 
         Height          =   225
         Left            =   5520
         Top             =   60
         Visible         =   0   'False
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   397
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
      Begin CCRProgressBar6.ccrpProgressBar pgbTeasers 
         Height          =   225
         Left            =   5520
         Top             =   60
         Visible         =   0   'False
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   397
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
   End
   Begin MSWinsockLib.Winsock wskRecorderSend 
      Left            =   4920
      Top             =   8280
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin ACTIVESOUNDRECORDERLib.ActiveSoundRecorder ActiveSoundRecorder2 
      Height          =   720
      Left            =   3240
      TabIndex        =   108
      Top             =   7080
      Width           =   720
      _Version        =   196608
      _ExtentX        =   1270
      _ExtentY        =   1270
      _StockProps     =   0
   End
   Begin ACTIVESOUNDRECORDERLib.ActiveSoundRecorder ActiveSoundRecorder1 
      Height          =   720
      Left            =   2040
      TabIndex        =   107
      Top             =   7080
      Width           =   720
      _Version        =   196608
      _ExtentX        =   1270
      _ExtentY        =   1270
      _StockProps     =   0
   End
   Begin ACTIVESOUNDEDITORLib.ActiveSoundEditor ActiveSoundEditor1 
      Height          =   720
      Left            =   5280
      TabIndex        =   106
      Top             =   7320
      Width           =   720
      _Version        =   65536
      _ExtentX        =   1270
      _ExtentY        =   1270
      _StockProps     =   0
   End
   Begin VB.PictureBox cntLeftHolder 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   4695
      Left            =   0
      ScaleHeight     =   311
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   927
      TabIndex        =   56
      Top             =   360
      Width           =   13935
      Begin VB.PictureBox pctSpaceWaveEditor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1160
         Left            =   0
         ScaleHeight     =   1155
         ScaleWidth      =   13695
         TabIndex        =   66
         Top             =   3480
         Width           =   13695
         Begin AIFCmp1.asxPowerButton btnExportSound 
            Height          =   255
            Left            =   11160
            TabIndex        =   109
            ToolTipText     =   "Save [Ctrl + S]"
            Top             =   120
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "EXPORT"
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
         Begin VB.TextBox txtVoiceTitle 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            Height          =   285
            Left            =   4960
            MaxLength       =   56
            TabIndex        =   96
            Top             =   120
            Width           =   4700
         End
         Begin VB.Frame fraMask 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   700
            Index           =   3
            Left            =   0
            TabIndex        =   74
            Top             =   460
            Width           =   11175
            Begin VB.PictureBox pctButtonHolder 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   495
               Index           =   4
               Left            =   4920
               Picture         =   "frmReceditor.frx":0E16
               ScaleHeight     =   495
               ScaleWidth      =   2535
               TabIndex        =   76
               Top             =   120
               Width           =   2535
               Begin AIFCmp1.asxPowerButton cmdEditCut 
                  Height          =   510
                  Left            =   0
                  TabIndex        =   77
                  ToolTipText     =   "Cut [Ctrl + X]"
                  Top             =   0
                  Width           =   510
                  _ExtentX        =   900
                  _ExtentY        =   900
                  FocusStyle      =   2
                  BorderStyle     =   0
                  Picture         =   "frmReceditor.frx":1A2C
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
                  Height          =   510
                  Left            =   480
                  TabIndex        =   78
                  ToolTipText     =   "Copy [Ctrl + C]"
                  Top             =   0
                  Width           =   510
                  _ExtentX        =   900
                  _ExtentY        =   900
                  FocusStyle      =   2
                  BorderStyle     =   0
                  Picture         =   "frmReceditor.frx":1F18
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
                  Height          =   510
                  Left            =   960
                  TabIndex        =   79
                  ToolTipText     =   "Paste [Ctrl + P]"
                  Top             =   0
                  Width           =   510
                  _ExtentX        =   900
                  _ExtentY        =   900
                  FocusStyle      =   2
                  BorderStyle     =   0
                  Picture         =   "frmReceditor.frx":2453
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
                  Height          =   510
                  Left            =   1440
                  TabIndex        =   80
                  ToolTipText     =   "Undo [Ctrl + Z]"
                  Top             =   0
                  Width           =   510
                  _ExtentX        =   900
                  _ExtentY        =   900
                  FocusStyle      =   2
                  BorderStyle     =   0
                  Picture         =   "frmReceditor.frx":29FD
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
                  Height          =   510
                  Left            =   1920
                  TabIndex        =   81
                  ToolTipText     =   "OK [Esc]"
                  Top             =   0
                  Width           =   510
                  _ExtentX        =   900
                  _ExtentY        =   900
                  FocusStyle      =   2
                  BorderStyle     =   0
                  Picture         =   "frmReceditor.frx":2FDD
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
            Begin AIFCmp1.asxPowerButton cmdSelectMarkedSelection 
               Height          =   240
               Left            =   3045
               TabIndex        =   75
               ToolTipText     =   "Select In/Out [Shift + I + O]"
               Top             =   60
               Visible         =   0   'False
               Width           =   330
               _ExtentX        =   582
               _ExtentY        =   423
               FocusStyle      =   2
               BackColor       =   4210752
               ShadowDkColor   =   16777215
               BorderStyle     =   3
               Caption         =   "sel"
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
            Begin AIFCmp1.asxPanel asxMarkInOut 
               Height          =   255
               Left            =   90
               Top             =   60
               Visible         =   0   'False
               Width           =   400
               _ExtentX        =   714
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   4210752
               ShadowColor     =   16777215
               Caption         =   "I/O"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16776960
            End
            Begin AIFCmp1.asxPowerButton cmdApplyEffects 
               Height          =   510
               Left            =   7440
               TabIndex        =   82
               ToolTipText     =   "Adjust volume"
               Top             =   120
               Width           =   510
               _ExtentX        =   900
               _ExtentY        =   900
               FocusStyle      =   2
               BorderStyle     =   0
               Picture         =   "frmReceditor.frx":3482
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
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   0
               Left            =   3870
               Top             =   60
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.000"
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
            Begin AIFCmp1.asxPowerButton cmdImport 
               Height          =   510
               Left            =   7920
               TabIndex        =   83
               ToolTipText     =   "Import"
               Top             =   120
               Width           =   510
               _ExtentX        =   900
               _ExtentY        =   900
               FocusStyle      =   2
               BorderStyle     =   0
               Picture         =   "frmReceditor.frx":3825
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
            Begin AIFCmp1.asxPowerButton btnSaveToRadio 
               Height          =   255
               Index           =   3
               Left            =   9840
               TabIndex        =   84
               Top             =   360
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
               Left            =   8520
               TabIndex        =   85
               Top             =   360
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
               Left            =   9840
               TabIndex        =   86
               Top             =   0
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
               Left            =   8520
               TabIndex        =   87
               Top             =   0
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
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   11
               Left            =   3420
               Top             =   60
               Width           =   400
               _ExtentX        =   714
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   4210752
               ShadowColor     =   16777215
               Caption         =   "crs"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   4
               Left            =   90
               Top             =   360
               Width           =   400
               _ExtentX        =   714
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   4210752
               ShadowColor     =   16777215
               Caption         =   "view"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   3
               Left            =   90
               Top             =   60
               Width           =   400
               _ExtentX        =   714
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   4210752
               ShadowColor     =   16777215
               Caption         =   "sel"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   12
               Left            =   3420
               Top             =   360
               Width           =   400
               _ExtentX        =   714
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   4210752
               ShadowColor     =   16777215
               Caption         =   "tot"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   1
               Left            =   3870
               Top             =   360
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.000"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   12632256
            End
            Begin AIFCmp1.asxPanel asxEditor 
               Height          =   255
               Index           =   10
               Left            =   3870
               Top             =   360
               Visible         =   0   'False
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   0
               ShadowColor     =   16777215
               Caption         =   "00:00.000"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   255
            End
            Begin AIFCmp1.asxPanel asxView 
               Height          =   255
               Index           =   0
               Left            =   520
               Top             =   360
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16776960
            End
            Begin AIFCmp1.asxPanel asxView 
               Height          =   255
               Index           =   1
               Left            =   1370
               Top             =   360
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   33023
            End
            Begin AIFCmp1.asxPanel asxView 
               Height          =   255
               Index           =   2
               Left            =   2210
               Top             =   360
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   65535
            End
            Begin AIFCmp1.asxPowerButton cmdDeselect 
               Height          =   240
               Left            =   3040
               TabIndex        =   88
               ToolTipText     =   "Remove selection [Shift + C]"
               Top             =   60
               Width           =   330
               _ExtentX        =   582
               _ExtentY        =   423
               FocusStyle      =   2
               BackColor       =   4210752
               ShadowDkColor   =   16777215
               BorderStyle     =   3
               Caption         =   "des"
               Enabled         =   0   'False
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
            Begin AIFCmp1.asxPanel asxMarkerInOutSelection 
               Height          =   255
               Left            =   2210
               Top             =   60
               Visible         =   0   'False
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   65535
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPanel asxMarkerIn 
               Height          =   255
               Left            =   520
               Top             =   60
               Visible         =   0   'False
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   16776960
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPanel asxMarkerOut 
               Height          =   255
               Left            =   1370
               Top             =   60
               Visible         =   0   'False
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   33023
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   0
            End
            Begin AIFCmp1.asxPanel asxSelection 
               Height          =   255
               Index           =   0
               Left            =   520
               Top             =   60
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   16776960
            End
            Begin AIFCmp1.asxPanel asxSelection 
               Height          =   255
               Index           =   1
               Left            =   1370
               Top             =   60
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   33023
            End
            Begin AIFCmp1.asxPanel asxSelection 
               Height          =   255
               Index           =   2
               Left            =   2210
               Top             =   60
               Width           =   810
               _ExtentX        =   1429
               _ExtentY        =   450
               BorderStyle     =   1
               BackColor       =   8421504
               ShadowColor     =   16777215
               Caption         =   "00:00.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TextColor       =   65535
            End
         End
         Begin VB.PictureBox pctButtonHolder 
            BorderStyle     =   0  'None
            Height          =   300
            Index           =   2
            Left            =   2760
            Picture         =   "frmReceditor.frx":3BD0
            ScaleHeight     =   300
            ScaleWidth      =   2085
            TabIndex        =   67
            Top             =   75
            Width           =   2080
            Begin AIFCmp1.asxPowerButton CommandStop 
               Height          =   300
               Left            =   1080
               TabIndex        =   68
               ToolTipText     =   "Stop [Space]"
               Top             =   0
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   1
               BackColor       =   8421504
               Picture         =   "frmReceditor.frx":42B8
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
               Height          =   300
               Left            =   720
               TabIndex        =   69
               ToolTipText     =   "Play from cursor or selection [Space]"
               Top             =   0
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   1
               Picture         =   "frmReceditor.frx":45E6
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
            Begin AIFCmp1.asxPowerButton commandPlay 
               Height          =   300
               Left            =   360
               TabIndex        =   70
               ToolTipText     =   "Play from start  [Ctrl + Space]"
               Top             =   0
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   1
               BackColor       =   8421504
               Picture         =   "frmReceditor.frx":49D3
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
               Height          =   300
               Left            =   1780
               TabIndex        =   71
               ToolTipText     =   "Record [Ctrl + R]"
               Top             =   0
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   1
               Picture         =   "frmReceditor.frx":4D95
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
               Height          =   300
               Left            =   0
               TabIndex        =   72
               ToolTipText     =   "Go to start [Ctrl + Home]"
               Top             =   0
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   1
               BackColor       =   8421504
               Picture         =   "frmReceditor.frx":52A5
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
               Height          =   300
               Left            =   1440
               TabIndex        =   73
               ToolTipText     =   "Go to end [Ctrl + End]"
               Top             =   0
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   1
               Picture         =   "frmReceditor.frx":5675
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
         Begin AIFCmp1.asxPowerButton cmdEditZoomOut 
            Height          =   255
            Left            =   120
            TabIndex        =   89
            ToolTipText     =   "Zoom Out [Ctrl + Down]"
            Top             =   120
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Picture         =   "frmReceditor.frx":599F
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
            Height          =   255
            Left            =   2325
            TabIndex        =   90
            ToolTipText     =   "Zoom In [Ctrl + Up]"
            Top             =   120
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Picture         =   "frmReceditor.frx":5A62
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
            Height          =   255
            Left            =   9840
            TabIndex        =   91
            ToolTipText     =   "Save [Ctrl + S]"
            Top             =   120
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "MENTÉS"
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
            Height          =   255
            Left            =   1080
            TabIndex        =   92
            ToolTipText     =   "Zoom to selection"
            Top             =   120
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   450
            FocusStyle      =   2
            BackColor       =   16777215
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":5B28
            Caption         =   "SELECTION"
            CaptionAlignment=   3
            CaptionOffsetX  =   2
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PictureAlignment=   5
            PictureOffsetX  =   2
         End
         Begin AIFCmp1.asxPowerButton cmdEditZoomToAll 
            Height          =   255
            Left            =   420
            TabIndex        =   93
            ToolTipText     =   "Zoom to all"
            Top             =   120
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   450
            FocusStyle      =   2
            BackColor       =   16777215
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":5BEE
            Caption         =   " ALL"
            CaptionAlignment=   3
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PictureAlignment=   5
            PictureOffsetX  =   2
         End
         Begin AIFCmp1.asxPowerButton btnEff 
            Height          =   240
            Left            =   9020
            TabIndex        =   94
            Top             =   150
            Visible         =   0   'False
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   423
            FocusStyle      =   2
            BackColor       =   4210752
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "eff"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   -2147483639
         End
         Begin AIFCmp1.asxPowerButton btnEffUndo 
            Height          =   240
            Left            =   9350
            TabIndex        =   95
            Top             =   150
            Visible         =   0   'False
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   423
            FocusStyle      =   2
            BackColor       =   4210752
            ShadowDkColor   =   16777215
            BorderStyle     =   3
            Caption         =   "und"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   -2147483639
         End
         Begin VB.PictureBox pctEffects 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   0  'None
            Height          =   1020
            Left            =   4920
            ScaleHeight     =   1020
            ScaleWidth      =   8235
            TabIndex        =   97
            Top             =   80
            Visible         =   0   'False
            Width           =   8235
            Begin VB.TextBox txtInitialVolume 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   960
               TabIndex        =   100
               Text            =   "100"
               Top             =   630
               Width           =   375
            End
            Begin VB.OptionButton optSelectedRange 
               BackColor       =   &H00808080&
               Caption         =   "kijelölt rész"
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
               Height          =   300
               Index           =   0
               Left            =   1800
               TabIndex        =   99
               Top             =   480
               Width           =   2655
            End
            Begin VB.OptionButton optSelectedRange 
               BackColor       =   &H00808080&
               Caption         =   "teljes hanganyag"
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
               Height          =   300
               Index           =   1
               Left            =   1800
               TabIndex        =   98
               Top             =   740
               Width           =   2655
            End
            Begin AIFCmp1.asxPowerButton cmdEffectsExit 
               Height          =   510
               Left            =   5520
               TabIndex        =   101
               Top             =   495
               Width           =   510
               _ExtentX        =   900
               _ExtentY        =   900
               FocusStyle      =   2
               BorderStyle     =   0
               Picture         =   "frmReceditor.frx":5CB1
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
            Begin AIFCmp1.asxPowerButton cmdEffectsOK 
               Height          =   510
               Left            =   4560
               TabIndex        =   102
               Top             =   495
               Width           =   510
               _ExtentX        =   900
               _ExtentY        =   900
               FocusStyle      =   2
               BorderStyle     =   0
               Picture         =   "frmReceditor.frx":60B7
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
            Begin AIFCmp1.asxPowerButton cmdEffectsUndo 
               Height          =   510
               Left            =   5040
               TabIndex        =   103
               Top             =   495
               Width           =   510
               _ExtentX        =   900
               _ExtentY        =   900
               FocusStyle      =   2
               BorderStyle     =   0
               Picture         =   "frmReceditor.frx":655C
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
            Begin VB.Label lblVolume 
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
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   120
               TabIndex        =   105
               Top             =   675
               Width           =   735
            End
            Begin VB.Label lblVolumePercent 
               BackStyle       =   0  'Transparent
               Caption         =   "%"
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
               Left            =   1440
               TabIndex        =   104
               Top             =   675
               Width           =   375
            End
         End
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3195
         Left            =   120
         ScaleHeight     =   213
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   700
         TabIndex        =   65
         Top             =   120
         Visible         =   0   'False
         Width           =   10500
      End
      Begin VB.PictureBox pctQuestion 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   520
         Left            =   2040
         ScaleHeight     =   525
         ScaleWidth      =   6735
         TabIndex        =   61
         Top             =   1320
         Visible         =   0   'False
         Width           =   6735
         Begin AIFCmp1.asxPowerButton cmdCloseOK 
            Height          =   255
            Left            =   4680
            TabIndex        =   62
            Top             =   120
            Width           =   840
            _ExtentX        =   1482
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "IGEN"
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
         Begin AIFCmp1.asxPowerButton cmdCloseCancel 
            Height          =   255
            Left            =   5640
            TabIndex        =   63
            Top             =   120
            Width           =   840
            _ExtentX        =   1482
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "NEM"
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
         Begin VB.Label lblQuestion 
            BackStyle       =   0  'Transparent
            Caption         =   "Bezárja anélkül, hogy mentené a hanganyagot?"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Left            =   240
            TabIndex        =   64
            Top             =   135
            Width           =   4335
         End
      End
      Begin VB.PictureBox pctEditorActivity 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   300
         Left            =   4440
         ScaleHeight     =   300
         ScaleWidth      =   2175
         TabIndex        =   59
         Top             =   1440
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
            TabIndex        =   60
            Top             =   45
            Width           =   1935
         End
      End
      Begin VB.PictureBox pctPeekHolder 
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         Height          =   2775
         Left            =   10680
         ScaleHeight     =   185
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   26
         TabIndex        =   58
         Top             =   120
         Width           =   390
         Begin levelm.LevelMeter LevelMeter2 
            Height          =   2700
            Left            =   210
            Top             =   60
            Width           =   135
            _ExtentX        =   238
            _ExtentY        =   4763
            Level           =   1
            MidColor        =   65280
            HiLevel         =   94
            MidLevel        =   87
            Border          =   0   'False
            Horizontal      =   0   'False
            Reverse         =   0   'False
            PeakDelay       =   500
            Gradient        =   0   'False
            Solid           =   -1  'True
         End
         Begin levelm.LevelMeter LevelMeter1 
            Height          =   2700
            Left            =   30
            Top             =   60
            Width           =   135
            _ExtentX        =   238
            _ExtentY        =   4763
            Level           =   1
            MidColor        =   65280
            HiLevel         =   94
            MidLevel        =   87
            Border          =   0   'False
            Horizontal      =   0   'False
            Reverse         =   0   'False
            PeakDelay       =   500
            Gradient        =   0   'False
            Solid           =   -1  'True
         End
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H00404040&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2775
         Left            =   120
         ScaleHeight     =   185
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   700
         TabIndex        =   57
         Top             =   120
         Visible         =   0   'False
         Width           =   10500
      End
   End
   Begin VB.Timer tmrUnload 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   2160
      Top             =   8280
   End
   Begin VB.PictureBox pctMarkerInOut 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   5760
      ScaleHeight     =   270
      ScaleWidth      =   3345
      TabIndex        =   54
      Top             =   8520
      Visible         =   0   'False
      Width           =   3375
   End
   Begin MSWinsockLib.Winsock wskRecorderReceive 
      Index           =   0
      Left            =   4440
      Top             =   8280
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Timer TimerRecordingDone 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   1440
      Top             =   8400
   End
   Begin VB.Timer tmrMain 
      Interval        =   100
      Left            =   960
      Top             =   8400
   End
   Begin VB.Timer TimerDisplayWaveform 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   480
      Top             =   7680
   End
   Begin VB.Timer TimerReload 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   360
      Top             =   8520
   End
   Begin VB.PictureBox cntRightHolder 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   11520
      Left            =   12360
      ScaleHeight     =   766
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   327
      TabIndex        =   15
      Top             =   360
      Width           =   4935
      Begin VB.PictureBox cntRightHolder_Log 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3900
         Left            =   4320
         ScaleHeight     =   260
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   275
         TabIndex        =   47
         Top             =   3480
         Width           =   4130
         Begin VB.CommandButton cmdCheckPlayerConnection 
            Caption         =   "connect"
            Height          =   255
            Left            =   120
            TabIndex        =   53
            Top             =   720
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.TextBox txtLogEvents 
            Appearance      =   0  'Flat
            BackColor       =   &H00808080&
            ForeColor       =   &H0000FFFF&
            Height          =   3525
            Left            =   0
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   48
            Top             =   0
            Width           =   4130
         End
      End
      Begin VB.PictureBox cntRightHolder_CLX 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3900
         Left            =   0
         ScaleHeight     =   260
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   275
         TabIndex        =   38
         Top             =   8040
         Width           =   4130
         Begin AIFCmp1.asxPowerButton btnTeaserPosition 
            Height          =   255
            Left            =   2160
            TabIndex        =   39
            Top             =   3600
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "DAL POZÍCIÓ"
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
         Begin AIFCmp1.asxPowerButton btnPFLCLXComp 
            Height          =   225
            Left            =   3760
            TabIndex        =   40
            Top             =   600
            Visible         =   0   'False
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   397
            FocusStyle      =   2
            BackColor       =   8421504
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":6B3C
            PictureDown     =   "frmReceditor.frx":6B9F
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
         Begin AIFCmp1.asxPanel asxTeasers 
            Height          =   255
            Left            =   0
            Top             =   1650
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   450
            BorderStyle     =   0
            Caption         =   "Teaser/hook összeállítás"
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
         Begin AIFCmp1.asxPanel asxCLXCompTitle 
            Height          =   255
            Left            =   0
            Top             =   340
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   450
            BorderStyle     =   0
            Caption         =   "CLX összeállítás"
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
         Begin AIFCmp1.asxPowerButton btnPFLTeaser 
            Height          =   225
            Left            =   3760
            TabIndex        =   41
            Top             =   2040
            Visible         =   0   'False
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   397
            FocusStyle      =   2
            BackColor       =   8421504
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":6C02
            PictureDown     =   "frmReceditor.frx":6C65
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
         Begin AIFCmp1.asxPowerButton btnTeaserNew 
            Height          =   255
            Left            =   0
            TabIndex        =   42
            Top             =   3600
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "ÚJ"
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
         Begin AIFCmp1.asxPowerButton btnTeaserDeleteSong 
            Height          =   255
            Left            =   720
            TabIndex        =   43
            Top             =   3600
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "DAL TÖRLÉSE"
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
         Begin AIFCmp1.asxPowerButton btnTeaserCreate 
            Height          =   255
            Left            =   3520
            TabIndex        =   44
            Top             =   3600
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "OK"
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
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxTeasers111 
            Height          =   1695
            Left            =   1440
            TabIndex        =   45
            Top             =   1920
            Visible         =   0   'False
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   2990
            _Version        =   393216
            BackColor       =   4210752
            ForeColor       =   14737632
            FixedRows       =   0
            FixedCols       =   0
            BackColorSel    =   12632256
            ForeColorSel    =   16777215
            BackColorBkg    =   4210752
            GridColor       =   14737632
            GridColorFixed  =   0
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            GridLinesUnpopulated=   1
            ScrollBars      =   2
            SelectionMode   =   1
            AllowUserResizing=   1
            BorderStyle     =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxCLXComp111 
            Height          =   975
            Left            =   1680
            TabIndex        =   46
            Top             =   360
            Visible         =   0   'False
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   1720
            _Version        =   393216
            BackColor       =   14737632
            ForeColor       =   14737632
            FixedRows       =   0
            FixedCols       =   0
            BackColorFixed  =   4210752
            BackColorSel    =   8421504
            ForeColorSel    =   16777215
            BackColorUnpopulated=   16777215
            GridColor       =   14737632
            GridColorFixed  =   0
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            GridLinesUnpopulated=   1
            ScrollBars      =   2
            SelectionMode   =   1
            AllowUserResizing=   1
            BorderStyle     =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxCLXComp 
            Height          =   1020
            Left            =   0
            TabIndex        =   49
            Top             =   600
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   1799
            _Version        =   393216
            BackColor       =   14737632
            ForeColor       =   0
            FixedCols       =   0
            BackColorFixed  =   4210752
            ForeColorFixed  =   14737632
            BackColorSel    =   8421504
            ForeColorSel    =   16777215
            BackColorUnpopulated=   16777215
            GridColor       =   16777215
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            GridLinesUnpopulated=   1
            ScrollBars      =   2
            SelectionMode   =   1
            AllowUserResizing=   1
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxTeasers 
            Height          =   1695
            Left            =   0
            TabIndex        =   50
            Top             =   1920
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   2990
            _Version        =   393216
            BackColor       =   14737632
            ForeColor       =   0
            FixedCols       =   0
            BackColorFixed  =   4210752
            ForeColorFixed  =   14737632
            BackColorSel    =   8421504
            ForeColorSel    =   16777215
            BackColorUnpopulated=   16777215
            GridColor       =   16777215
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            GridLinesUnpopulated=   1
            ScrollBars      =   2
            SelectionMode   =   1
            AllowUserResizing=   1
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
      End
      Begin VB.PictureBox cntRightHolder_Settings 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3600
         Left            =   0
         ScaleHeight     =   240
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   275
         TabIndex        =   22
         Top             =   4440
         Width           =   4130
         Begin VB.CheckBox chkCreateTemporaryFile 
            BackColor       =   &H00808080&
            Caption         =   "Biztonsági másolat készítése"
            ForeColor       =   &H00E0E0E0&
            Height          =   375
            Left            =   240
            TabIndex        =   33
            Top             =   1560
            Width           =   3135
         End
         Begin VB.ComboBox cboInList 
            Height          =   315
            Left            =   1080
            TabIndex        =   32
            Top             =   3050
            Width           =   735
         End
         Begin VB.CheckBox chkNoticeOnUnsavedRecord 
            BackColor       =   &H00808080&
            Caption         =   "Felvétenél figyelmeztés ha nincs elmentve"
            ForeColor       =   &H00E0E0E0&
            Height          =   375
            Left            =   240
            TabIndex        =   31
            Top             =   1200
            Width           =   3855
         End
         Begin VB.Frame fraWaveColor 
            Appearance      =   0  'Flat
            BackColor       =   &H00808080&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   585
            Left            =   120
            TabIndex        =   28
            Top             =   2400
            Width           =   2175
            Begin VB.OptionButton optWaveColor 
               BackColor       =   &H00808080&
               Caption         =   "narancssárga"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000080FF&
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   30
               Top             =   240
               Width           =   1935
            End
            Begin VB.OptionButton optWaveColor 
               BackColor       =   &H00808080&
               Caption         =   "kék"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFF00&
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   29
               Top             =   0
               Width           =   1335
            End
         End
         Begin VB.Frame fraEncodeMode 
            Appearance      =   0  'Flat
            BackColor       =   &H00808080&
            BorderStyle     =   0  'None
            Caption         =   "Frame1"
            ForeColor       =   &H80000008&
            Height          =   975
            Left            =   2520
            TabIndex        =   25
            Top             =   360
            Width           =   1455
            Begin VB.OptionButton optEncodeMode 
               BackColor       =   &H00808080&
               Caption         =   "mode 2 (WAV)"
               ForeColor       =   &H00C0E0FF&
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   27
               Top             =   400
               Width           =   1335
            End
            Begin VB.OptionButton optEncodeMode 
               BackColor       =   &H00808080&
               Caption         =   "mode 1 (MP3)"
               ForeColor       =   &H00C0E0FF&
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   26
               Top             =   120
               Width           =   1335
            End
         End
         Begin VB.OptionButton optRecMode 
            BackColor       =   &H00808080&
            Caption         =   "Új felvétel"
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   24
            Top             =   500
            Width           =   2055
         End
         Begin VB.OptionButton optRecMode 
            BackColor       =   &H00808080&
            Caption         =   "Felvétel folytatása"
            ForeColor       =   &H0000FFFF&
            Height          =   375
            Index           =   1
            Left            =   240
            TabIndex        =   23
            Top             =   720
            Width           =   2055
         End
         Begin AIFCmp1.asxPowerButton btnReset 
            Height          =   255
            Left            =   3360
            TabIndex        =   55
            ToolTipText     =   "Save [Ctrl + S]"
            Top             =   3120
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   450
            BorderStyle     =   3
            Caption         =   "RESET"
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
         Begin VB.Label lblInList2 
            BackStyle       =   0  'Transparent
            Caption         =   "felvétel"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   1920
            TabIndex        =   37
            Top             =   3100
            Width           =   855
         End
         Begin VB.Label lblInlist1 
            BackStyle       =   0  'Transparent
            Caption         =   "Listában:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   240
            TabIndex        =   36
            Top             =   3120
            Width           =   855
         End
         Begin VB.Label lblWaveformColor 
            BackStyle       =   0  'Transparent
            Caption         =   "Hullámforma színe:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   240
            TabIndex        =   35
            Top             =   2160
            Width           =   1695
         End
         Begin VB.Label lblRecordMode 
            BackStyle       =   0  'Transparent
            Caption         =   "Felvétel módja:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   240
            TabIndex        =   34
            Top             =   240
            Width           =   1935
         End
      End
      Begin VB.PictureBox cntRightHolder_Sounds 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3900
         Left            =   0
         ScaleHeight     =   260
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   275
         TabIndex        =   16
         Top             =   0
         Width           =   4130
         Begin VB.ComboBox cboVoiceGroups 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            ItemData        =   "frmReceditor.frx":6CC8
            Left            =   0
            List            =   "frmReceditor.frx":6CCA
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   3570
            Width           =   2925
         End
         Begin AIFCmp1.asxPowerButton btnPFL 
            Height          =   225
            Left            =   3600
            TabIndex        =   17
            Top             =   960
            Visible         =   0   'False
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   397
            FocusStyle      =   2
            BackColor       =   8421504
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":6CCC
            PictureDown     =   "frmReceditor.frx":6D2F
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
         Begin AIFCmp1.asxPowerButton btnAddToPlayer 
            Height          =   225
            Left            =   3600
            TabIndex        =   18
            Top             =   600
            Visible         =   0   'False
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   397
            FocusStyle      =   2
            BackColor       =   8421504
            BorderStyle     =   0
            Picture         =   "frmReceditor.frx":6D92
            PictureDown     =   "frmReceditor.frx":6E70
            PictureOver     =   "frmReceditor.frx":6F4E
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
         Begin AIFCmp1.asxPowerButton cmdOpenVoice 
            Height          =   255
            Left            =   3000
            TabIndex        =   20
            Top             =   3600
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   450
            BackColor       =   65280
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "MEGNYIT"
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxVoice 
            Height          =   3150
            Left            =   0
            TabIndex        =   21
            Top             =   0
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   5556
            _Version        =   393216
            BackColor       =   14737632
            ForeColor       =   0
            FixedCols       =   0
            BackColorFixed  =   4210752
            ForeColorFixed  =   14737632
            BackColorSel    =   8421504
            ForeColorSel    =   16777215
            BackColorUnpopulated=   16777215
            GridColor       =   12632256
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            FillStyle       =   1
            GridLinesUnpopulated=   1
            ScrollBars      =   2
            SelectionMode   =   1
            AllowUserResizing=   1
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin AIFCmp1.asxPanel asxRecordDisplay 
            Height          =   580
            Left            =   0
            Top             =   3320
            Visible         =   0   'False
            Width           =   4125
            _ExtentX        =   7276
            _ExtentY        =   1032
            BorderStyle     =   0
            BorderLeft      =   0   'False
            BorderTop       =   0   'False
            BorderRight     =   0   'False
            BorderBottom    =   0   'False
            BackColor       =   0
            Caption         =   "00:00.000 "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   20.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   255
            CaptionAlignment=   5
            Begin AIFCmp1.asxPanel asxRecord 
               Height          =   195
               Left            =   360
               Top             =   160
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   344
               BorderStyle     =   0
               BackColor       =   255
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
         End
      End
   End
   Begin VB.PictureBox pctRight 
      Align           =   4  'Align Right
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   10575
      Left            =   15915
      ScaleHeight     =   10545
      ScaleWidth      =   45
      TabIndex        =   10
      Top             =   375
      Width           =   69
   End
   Begin VB.PictureBox pctBottom 
      Align           =   2  'Align Bottom
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Height          =   150
      Left            =   0
      Picture         =   "frmReceditor.frx":702C
      ScaleHeight     =   10
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1066
      TabIndex        =   4
      Top             =   11280
      Width           =   15990
   End
   Begin VB.PictureBox cntButtonHolder_Main 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   360
      Left            =   11150
      Picture         =   "frmReceditor.frx":7331
      ScaleHeight     =   24
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   276
      TabIndex        =   0
      Top             =   0
      Width           =   4140
      Begin AIFCmp1.asxPowerButton btnMinimise 
         Height          =   225
         Left            =   3510
         TabIndex        =   14
         Top             =   60
         Width           =   240
         _ExtentX        =   423
         _ExtentY        =   397
         FocusStyle      =   2
         BorderStyle     =   0
         Picture         =   "frmReceditor.frx":75FA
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
         PictureAlignment=   3
         PictureOffsetX  =   1
      End
      Begin AIFCmp1.asxPowerButton cmdTabSelect 
         Height          =   225
         Index           =   1
         Left            =   900
         TabIndex        =   1
         Top             =   60
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   397
         FocusStyle      =   2
         BackColor       =   0
         ShadowColor     =   -2147483635
         ShadowDkColor   =   -2147483634
         BorderStyle     =   0
         Caption         =   "BEÁLLÍTÁSOK"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   16777215
         TextColor       =   14737632
      End
      Begin AIFCmp1.asxPowerButton cmdTabSelect 
         Height          =   225
         Index           =   0
         Left            =   75
         TabIndex        =   2
         Top             =   60
         Width           =   760
         _ExtentX        =   1349
         _ExtentY        =   397
         FocusStyle      =   2
         BackColor       =   0
         ShadowColor     =   -2147483635
         ShadowDkColor   =   -2147483634
         BorderStyle     =   0
         Caption         =   "FELVÉTEL"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   16777215
         TextColor       =   14737632
      End
      Begin AIFCmp1.asxPowerButton cmdTabSelect 
         Height          =   225
         Index           =   3
         Left            =   2580
         TabIndex        =   3
         Top             =   60
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   397
         FocusStyle      =   2
         BackColor       =   0
         HighlightColor  =   8421504
         ShadowColor     =   -2147483635
         ShadowDkColor   =   -2147483634
         BorderStyle     =   0
         Caption         =   "NAPLÓ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   16777215
         TextColor       =   14737632
      End
      Begin AIFCmp1.asxPowerButton cmdTabSelect 
         Height          =   225
         Index           =   2
         Left            =   2055
         TabIndex        =   8
         Top             =   60
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   397
         FocusStyle      =   2
         BackColor       =   0
         HighlightColor  =   8421504
         ShadowColor     =   -2147483635
         ShadowDkColor   =   -2147483634
         BorderStyle     =   0
         Caption         =   "CLX"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   16777215
         TextColor       =   14737632
      End
      Begin AIFCmp1.asxPowerButton btnClose 
         Height          =   225
         Left            =   3825
         TabIndex        =   13
         Top             =   60
         Width           =   240
         _ExtentX        =   423
         _ExtentY        =   397
         FocusStyle      =   2
         BorderStyle     =   0
         Picture         =   "frmReceditor.frx":76FA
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
         PictureAlignment=   3
         PictureOffsetX  =   1
      End
      Begin AIFCmp1.asxPowerButton btnPlayerMover 
         Height          =   225
         Left            =   3195
         TabIndex        =   52
         Top             =   60
         Width           =   240
         _ExtentX        =   423
         _ExtentY        =   397
         FocusStyle      =   2
         BorderStyle     =   0
         Picture         =   "frmReceditor.frx":7814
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
         PictureAlignment=   3
         PictureOffsetX  =   1
      End
   End
   Begin VB.PictureBox pctCaptionBar 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   380
      Left            =   0
      Picture         =   "frmReceditor.frx":78FB
      ScaleHeight     =   25
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1066
      TabIndex        =   11
      Top             =   0
      Width           =   15990
      Begin VB.Label lblCaption 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "RecEditor"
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
         Height          =   225
         Left            =   900
         TabIndex        =   12
         Top             =   90
         Width           =   915
      End
   End
   Begin VB.PictureBox pctLeft 
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   4170
      Left            =   -8
      ScaleHeight     =   4110
      ScaleWidth      =   15
      TabIndex        =   9
      Top             =   0
      Width           =   69
   End
End
Attribute VB_Name = "frmReceditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit: DefObj A-Z

Public WithEvents TimerPlaybackPos As ccrpTimer
Attribute TimerPlaybackPos.VB_VarHelpID = -1

Dim unloadTime As Integer

Public remotePort As Integer
Public remoteCommandIS As String

Public toLogEvents As Boolean

' form move
Private blnMoving As Boolean
Private MouseDownX As Integer
Private MouseDownY As Integer

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Private Const GWL_STYLE = (-16)
Private Const WS_SYSMENU = &H80000

Dim selScroll As String

Dim editorActionIs As String
Dim editedIs As Boolean
Dim AfterEditedAction As String


' editor
Dim m_nMousePressPos As Long
Dim m_nMousePressDiff As Single

' teaser
Dim teaserFileExist As Boolean

Dim teaserArray() As String
Dim creatingTeasers As Boolean
Dim creatingUnderlay As Boolean
Dim teaserIndex As Integer
Dim teaserMaxIndex As Integer
Dim teaserLengthPrevious As Long
Dim teaserLengthBeforeMix As Long

Dim isZoomed As Boolean
Dim zoomDirection As String

Dim sSourceRowVoices As Long
Dim sSourceRowCLXComp As Integer
Dim sSourceRowTeasers As Integer

' global editor position values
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


Dim m_bRecAppendMode As Boolean

Dim recordCalledFromFadeEditor As Boolean   ' no need to load if called from fadeeditor
Dim temporaryFile As String


' database
Private updatedVoice As Boolean

Public selvoiceGroupID As Long
Public selVoiceID As Long
Public selVoiceFile As String
Public selVoiceTitle As String

' database flexgrid
Public selFlxVoiceGroupID As Long
Public selFlxVoiceID As Long
Public selFlxVoiceFile As String
Public selFlxVoiceTitle As String


Dim formLoaded As Boolean
Dim waveformLoaded As Boolean

Public posIs As Integer

Dim recendRecordsDeleted As Boolean

Dim controlPressed As Boolean
Dim shiftAndKeyPressed_I As Boolean

Dim markerInPosition As Long
Dim markerOutPosition As Long

Dim scrollCanStart As Boolean














Private Sub btnPlayerMover_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler

    If Button = 1 Then
        blnMoving = True
        MouseDownX = x
        MouseDownY = Y
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "btnPlayerMover_MouseDown: " & Err.Description)
End Sub

Private Sub btnPlayerMover_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim a As Long
    Dim b As Long
    
    If blnMoving Then

        a = Me.Left + (x - MouseDownX)
        b = Me.top + (Y - MouseDownY)

        Me.Left = a
        Me.top = b
        
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "btnPlayerMover_MouseMove: " & Err.Description)
End Sub

Private Sub btnPlayerMover_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler

    If Button = 1 Then
        blnMoving = False
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "btnPlayerMover_MouseUp: " & Err.Description)
End Sub



Private Sub cmdCheckPlayerConnection_Click()
    remotePort = 3901
    remoteCommandIS = "|WSKPL|vokb|"
    sendCommandToPlayer
End Sub









'Private Sub Command1_Click()
'    remoteCommandIS = "|WSKPL|vocl|"
'        sendCommandToPlayer
'End Sub

Private Sub pctCaptionBar_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler

    If Button = 1 Then
        blnMoving = True
        MouseDownX = x
        MouseDownY = Y
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctCaptionBar_MouseDown: " & Err.Number)
End Sub

Private Sub pctCaptionBar_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler

    Dim a As Long
    Dim b As Long

    If blnMoving Then
        
        DoEvents

        a = Me.Left + (x - MouseDownX)
        b = Me.top + (Y - MouseDownY)

        Me.Left = a
        Me.top = b

    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "pctCaptionBar_MouseMove: " & Err.Number)
End Sub

Private Sub pctCaptionBar_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler

    If Button = 1 Then
        blnMoving = False
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "pctCaptionBar_MouseUp: " & Err.Number)
End Sub









Private Sub tmrMain_Timer()
On Error GoTo ErrorHandler

   'asxStatusEditor.Caption = time 'displayRangeStart & " " & displayRangeStart + displayRangeDuration
   'asxStatusEditor.Caption = remoteCommandIS 'Me.wskRecorderReceive.State '    editorActionIs
   
   'asxStatusEditor.Caption = "upd: " & updatedVoice & " FromFadeEditor: " & recordCalledFromFadeEditor 'creatingTeasers 'm_nMousePressPos '& " - " & displayRangeDuration & " * " & m_nMousePressDiff
   
   asxEditCondition.Caption = editorActionIs
   
   'lblCaption.Caption = creatingPeek
   
   Call checkIdle(btnConnMode(0))
   
   If time = "1:00:00" Then
        recendRecordsDeleted = False
   ElseIf time = "2:00:00" Then
        If recendRecordsDeleted = False Then
            recendRecordsDeleted = True
            Call DeleteAllFiles(defLocalTMPPath)
        End If
   End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrMain_Timer: " & Err.Number)
End Sub
'***********************************************************************************
'***********************************************************************************
'** EDITOR
'***********************************************************************************
'***********************************************************************************
Private Sub EditorLoadFile(FileName As String)
On Error GoTo ErrorHandler

    ' free the actual editing session
    ActiveSoundEditor1.CloseSound
    
    ' reset formatted strings
    asxSelection(0).Caption = "00:00.00"
    asxSelection(1).Caption = "00:00.00"
    asxSelection(2).Caption = "00:00.00"
    
    asxEditor(1).Caption = "00:00.00"
    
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
        addLogEvent "Cannot load file " & FileName & " due to error " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
        Exit Sub
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "EditorLoadFile: " & Err.Number)
End Sub

'***********************************************************************************
'*** LOAD
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundLoadingDone(ByVal bResult As ACTIVESOUNDEDITORLib.enumBoolean)
On Error GoTo ErrorHandler

    asxStatusEditor.Caption = "" 'Status: Idle"
    asxStatusEditor.Refresh
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    
    If bResult = BOOL_FALSE Then
        addLogEvent "cannot complete loading: " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
        ActiveSoundEditor1.CloseSound
    End If
    
    ActiveSoundEditor1.WaveformAnalyzer.Show BOOL_TRUE
    
    editorActionIs = "loading done"
            
    ' force analysis of the loaded sound
    TimerReload.Enabled = True
    
    ' reset buttons
    btnSaveToRadio(0).BackColor = &H8000000F
    btnSaveToRadio(1).BackColor = &H8000000F
    btnSaveToRadio(2).BackColor = &H8000000F
    btnSaveToRadio(3).BackColor = &H8000000F
    
    Screen.MousePointer = vbDefault
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundLoadingDone: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundLoadingPerc(ByVal nPercentage As Integer)
On Error GoTo ErrorHandler

    If pgbVoiceEditor.value = nPercentage Then
        ' no change
        Exit Sub
    End If
    
    pgbVoiceEditor.value = nPercentage
    asxStatusEditor.Caption = "Loading... " & nPercentage & "%"
    pgbVoiceEditor.Refresh
    asxStatusEditor.Refresh
    
    pctEditorActivity.Visible = True
    lblActivity.Caption = "Loading... " & nPercentage & "%"
    'LevelMeter3.Level = nPercentage
    
    editorActionIs = "loading"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundLoadingPerc: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundLoadingStarted()
On Error GoTo ErrorHandler

    asxStatusEditor.Caption = "Loading... 0%"
    lblActivity.Caption = "Loading... 0%"
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    pgbVoiceEditor.Visible = True
    pctEditorActivity.Visible = True
    pctEditorActivity.ZOrder 0
    pgbVoiceEditor.Refresh
    asxStatusEditor.Refresh
    pctEditorActivity.Refresh
    
    
    
    editorActionIs = "loading"
    
    Screen.MousePointer = vbHourglass
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundLoadingStarted: " & Err.Number)
End Sub

'***********************************************************************************
'*** ANALISE
'***********************************************************************************
Private Sub ActiveSoundEditor1_WaveAnalysisStart()
On Error GoTo ErrorHandler

    asxStatusEditor.Caption = "Status: Analyzing waveform..."
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    pgbVoiceEditor.Visible = True
    pctEditorActivity.Visible = True
    
    
    'Debug.Print "WaveAnalysisStart"
    
    editorActionIs = "build waveform"

    pgbVoiceEditor.Refresh
    asxStatusEditor.Refresh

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

Private Sub ActiveSoundEditor1_WaveAnalysisStop(ByVal nTotalPeaksDetected As Long, ByVal fPeakDurationInMs As Single)
On Error GoTo ErrorHandler

    ' force a refresh of the waveform analyzer
    TimerDisplayWaveform.Enabled = True
        
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    asxStatusEditor.Caption = "" 'Idle"
    
    'Debug.Print "WaveAnalysisStop"
    
    editorActionIs = "display waveform"

    commandPlay.Enabled = True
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

Private Sub ActiveSoundEditor1_WaveAnalyzerMouseAction(ByVal nAction As ACTIVESOUNDEDITORLib.enumMouseActions, ByVal nFlags As Long, ByVal nPressPosInPix As Long, ByVal nPressPosInMs As Long)
10    On Error GoTo ErrorHandler
          
          ' added 090717 for smart zoom
          ' added 090731 MOUSE_ACTION_RIGHT_DOWN added for play and stop
          
20         selScroll = "editor"
           
          ' startPos is from ActiveSoundEditor1_WaveAnalyzerSelectionChange, pecause nPressPosInMs is endPos!!!
          
          ' only first mouse event from 3 events
30        If nAction = MOUSE_ACTION_LEFT_CLICK Then
40            If editorActionIs = "play" Then
50                Call CommandStop_Click
60            End If
70            m_nMousePressPos = startPos
80            If displayRangeDuration > startPos Then
90                m_nMousePressDiff = startPos / displayRangeDuration
100           Else
                  'm_nMousePressDiff = displayRangeStart / displayRangeDuration
      '            Debug.Print "__________________"
110           End If
              
      '        Debug.Print "Diff: " & startPos & "/" & displayRangeDuration

120           If m_nMousePressPos > 0 Then
130               If teaserFileExist = True Then btnTeaserPosition.Enabled = True
140           Else
150               btnTeaserPosition.Enabled = False
160           End If

              asxMarkerIn.Visible = False
              asxMarkerOut.Visible = False
              asxMarkerInOutSelection.Visible = False
              
170           'pctLeft.SetFocus
180       ElseIf nAction = MOUSE_ACTION_LEFT_DOWN Then
              asxMarkerIn.Visible = False
              asxMarkerOut.Visible = False
              asxMarkerInOutSelection.Visible = False
190       ElseIf nAction = MOUSE_ACTION_RIGHT_DOWN Then
              asxMarkerIn.Visible = False
              asxMarkerOut.Visible = False
              asxMarkerInOutSelection.Visible = False
200           Call CommandPlaySelection_Click
210       End If
          
220   Exit Sub
ErrorHandler:
230       Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerMouseAction: " & Err.Description & " " & Erl)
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
            ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange 0, soundLength
            m_nMousePressPos = startPos
            If displayRangeDuration > startPos Then m_nMousePressDiff = startPos / displayRangeDuration
        Else
            If setEndPos > soundLength Then
                setBeginPos = soundLength - displayRangeDuration
                setEndPos = soundLength
                ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange soundLength - displayRangeDuration, soundLength
            Else
                ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange setBeginPos, setEndPos
            End If
        End If
        
        displayRangeStart = setBeginPos
        displayRangeEnd = setEndPos
        displayRangeDuration = setEndPos - setBeginPos
    End If
    
    asxView(0).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(displayRangeStart, BOOL_TRUE, BOOL_TRUE), 4, 11)
    asxView(1).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(displayRangeEnd, BOOL_TRUE, BOOL_TRUE), 4, 11)
    asxView(2).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(displayRangeDuration, BOOL_TRUE, BOOL_TRUE), 4, 11)
 
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerDisplayRangeChange: " & Err.Description & " " & Erl)
End Sub

Private Sub ActiveSoundEditor1_WaveAnalyzerSelectionChange(ByVal bSelectionAvailable As ACTIVESOUNDEDITORLib.enumBoolean, ByVal nBeginPosInMs As Long, ByVal nEndPosInMs As Long)
10    On Error GoTo ErrorHandler

20        startPos = nBeginPosInMs
30        endPos = nEndPosInMs
         
40        If bSelectionAvailable = BOOL_TRUE Then
              ' check if this is not only a position selection
50            If nEndPosInMs - nBeginPosInMs > 0 Then
60                cmdDeselect.Enabled = True
                  ' selection can be played
                  'commandPlaySelection.Visible = True
70            Else
80                cmdDeselect.Enabled = False
                  ' selection cannot be played because it's simply a position selection
                  'commandPlaySelection.Visible = False 'True
90            End If
              
              ' display formatted strings
              ' selection beginning, end selection
100           asxSelection(0).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(nBeginPosInMs, BOOL_TRUE, BOOL_TRUE), 4, 11)
110           asxSelection(1).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(nEndPosInMs, BOOL_TRUE, BOOL_TRUE), 4, 11)
120           asxSelection(2).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(nEndPosInMs - nBeginPosInMs, BOOL_TRUE, BOOL_TRUE), 4, 11)
              
130           asxEditor(0).Caption = asxSelection(0).Caption
140       Else
              'commandPlaySelection.Visible = False
              ' selection beginning, end selection
              ' display formatted strings
150           cmdDeselect.Enabled = False
              
160           asxSelection(0).Caption = "00:00.000"
170           asxSelection(1).Caption = "00:00.000"
180           asxSelection(2).Caption = "00:00.000"
190       End If
          
200       If (endPos - startPos) > 0 Then
210           optSelectedRange(0).value = True
220           optSelectedRange(1).value = False
230       Else
240           optSelectedRange(0).value = False
250           optSelectedRange(1).value = True
260       End If

270   Exit Sub
ErrorHandler:
280       Call ErrorLogWrite("ERR", "ActiveSoundEditor1_WaveAnalyzerSelectionChange: " & Err.Description & " " & Erl)
End Sub



'***********************************************************************************
'*** SAVE
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundExportDone(ByVal nResult As ACTIVESOUNDEDITORLib.enumErrorCodes)
On Error GoTo ErrorHandler
    
    Dim soundPath As String
    
    'addLogEvent "SoundSaveDone"
    
    DoEvents
    asxStatusEditor.Caption = "" '"Status: Idle"
    
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    asxStatusEditor.Refresh
    
    editorActionIs = "saving done"
    pctEditorActivity.Visible = False
    
    flxVoice.Enabled = True
    DoEvents
    
    If nResult <> ERR_NOERROR Then
        addLogEvent "Export failed with the following error code: " & nResult
        Call ErrorLogWrite("ERR", "Sound export error: " & nResult)
        Screen.MousePointer = vbDefault
        Exit Sub
        editedIs = False
        
    End If
    
    pctEditorActivity.Visible = True
    lblActivity.Caption = "Creating peak..."
    creatingPeek = True
    Call CreateWaveFormPeakFile24(selVoiceFile, pgbVoiceEditor)
    creatingPeek = False

    pctEditorActivity.Visible = False

    If recordCalledFromFadeEditor = True Then
        soundPath = get42SoundPath("V", selVoiceID)
        remoteCommandIS = "|WSKPL|voop|V|" & txtVoiceTitle.text & "|" & ActiveSoundEditor1.GetSoundDuration() & "|" & selVoiceID & "|" & soundPath
        sendCommandToPlayer
        Call setPosition(0)
    End If

    Screen.MousePointer = vbDefault
    
    editedIs = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundExportDone: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundExportPerc(ByVal nPercentage As Long)
On Error GoTo ErrorHandler
    
    DoEvents
    
    'addLogEvent "SoundExportPerc: " & nPercentage
    
    If nPercentage > 0 And nPercentage < 100 Then
        asxStatusEditor.Caption = "Saving... " & nPercentage & "%"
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

Private Sub ActiveSoundEditor1_SoundExportStarted()
On Error GoTo ErrorHandler

    asxStatusEditor.Caption = "Saving... 0%"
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

'***********************************************************************************
'*** PLAY POSITIONS
'***********************************************************************************
Private Sub ActiveSoundEditor1_SoundPlaybackDone()
On Error GoTo ErrorHandler

    TimerPlaybackPos.Enabled = False
    
    editorActionIs = "playback done"
    
    
    commandPlay.Visible = True
    commandPlaySelection.Visible = True
    CommandStartRec.Visible = True
    
    commandGotoStart.Visible = True
    commandGoToEnd.Visible = True
    
    scrollCanStart = False
    
    
'    LabelStatus.Caption = "Status: Idle"
'    CommandPause.Caption = "Pause"
'    ProgressBar1.Visible = False
'    LabelStatus.Refresh
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackDone: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundPlaybackPaused()
On Error GoTo ErrorHandler


    editorActionIs = "playback paused"
    
'    LabelStatus.Caption = "Status: Playback paused"
'    CommandPause.Caption = "Resume"
'    LabelStatus.Refresh
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackPaused: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundPlaybackPlaying()
On Error GoTo ErrorHandler

    
    commandPlay.Visible = False
    commandPlaySelection.Visible = False
    CommandStartRec.Visible = False
    
    commandGotoStart.Visible = False
    commandGoToEnd.Visible = False
    
    CommandStop.Visible = True

    
    editorActionIs = "play"
    
    scrollCanStart = False
    
    'Dim nPosition As Long
    'nPosition = ActiveSoundEditor1.GetPlaybackPosition()
    
    'asxEditor(0).Caption = ActiveSoundEditor1.GetFormattedTime(nPosition, BOOL_FALSE, BOOL_TRUE)
    
    
    'ProgressBar1.Value = 0
    'ProgressBar1.Visible = True
    'CommandPause.Caption = "Pause"
    'LabelStatus.Refresh
    
    TimerPlaybackPos.Enabled = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackPlaying: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundPlaybackStopped()
On Error GoTo ErrorHandler

    TimerPlaybackPos.Enabled = False
    editorActionIs = "stop"
    
    commandPlay.Visible = True
    commandPlaySelection.Visible = True
    CommandStartRec.Visible = True
    
    commandGotoStart.Visible = True
    commandGoToEnd.Visible = True
    
    scrollCanStart = False
    
'    LabelStatus.Caption = "Status: Idle"
'    CommandPause.Caption = "Pause"
'    ProgressBar1.Visible = False
'    LabelStatus.Refresh
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundPlaybackStopped: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingStarted()
On Error GoTo ErrorHandler

    CommandStartRec.Visible = False
    CommandStop.Visible = True
    
    commandPlay.Visible = False
    commandPlaySelection.Visible = False
    
    commandGotoStart.Visible = False
    commandGoToEnd.Visible = False
    
    editorActionIs = "record"
    
    asxRecordDisplay.ZOrder 0
    asxRecordDisplay.Visible = True
    
    'flxVoice.height = flxVoice.height - 200
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingStopped(ByVal bResult As ACTIVESOUNDRECORDERLib.enumBoolean)
On Error GoTo ErrorHandler

    ' force loading the recording session into the editor
    TimerRecordingDone.Enabled = True

    CommandStartRec.Visible = True
    CommandStop.Visible = False
    
    commandPlay.Visible = True
    commandPlaySelection.Visible = True
    
    commandGotoStart.Visible = True
    commandGoToEnd.Visible = True
    
    editorActionIs = "record stopped"
    
    editedIs = True
    
    asxRecordDisplay.Visible = False
    
    LevelMeter1.Level = 1
    LevelMeter2.Level = 1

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


Private Sub ActiveSoundRecorder2_RecordingStarted()
On Error GoTo ErrorHandler
    
    If toLogEvents = True Then addLogEvent "Recorder2 start record"
    
    If recordCalledFromFadeEditor = True Then
        asxRecordDisplay.ZOrder 0
        asxRecordDisplay.Visible = True
        
        editorActionIs = "record"
        
        remoteCommandIS = "|WSKPL|vokb|"
        sendCommandToPlayer
        
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder2_RecordingStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder2_RecordingStopped(ByVal bResult As ACTIVESOUNDRECORDERLib.enumBoolean)
On Error GoTo ErrorHandler
    
    If recordCalledFromFadeEditor = True Then
        remoteCommandIS = "|WSKPL|voke|"
        sendCommandToPlayer
    End If
    
    editorActionIs = "record stopped"
    
    Call SaveTempFileToDatabase
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder2_RecordingStopped: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder2_VUMeterValueChange(ByVal nPeakLeft As Integer, ByVal nPeakRight As Integer)
On Error GoTo ErrorHandler
    
    If recordCalledFromFadeEditor = True Then
        LevelMeter1.Level = nPeakLeft / 327
        LevelMeter2.Level = nPeakRight / 327
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder2_VUMeterValueChange: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder2_RecordingDuration(ByVal nDuration As Long)
On Error GoTo ErrorHandler

    If recordCalledFromFadeEditor = True Then asxRecordDisplay.Caption = ActiveSoundRecorder2.GetFormattedTime(nDuration, BOOL_TRUE, BOOL_TRUE) & "  "

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingDuration: " & Err.Number)
End Sub

'***********************************************************************************
'*** EDIT
'***********************************************************************************
Private Sub ActiveSoundEditor1_WaveAnalysisDone(ByVal nTotalPeaksDetected As Long, ByVal fPeakDurationInMs As Single, ByVal nMaxPeakLeft As Long, ByVal nMaxPeakRight As Long)
On Error GoTo ErrorHandler
 
    'Debug.Print "WaveAnalysisDone"
    editorActionIs = ""

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "ActiveSoundEditor1_WaveAnalysisDone: " & Err.Description)
End Sub



Private Sub ActiveSoundEditor1_SoundEditDone(ByVal nCommand As ACTIVESOUNDEDITORLib.enumSoundEditCommands, ByVal bResult As ACTIVESOUNDEDITORLib.enumBoolean)
On Error GoTo ErrorHandler

    asxStatusEditor.Caption = "" '"Status: Idle"
    pgbVoiceEditor.Visible = False
    pctEditorActivity.Visible = False
    
    editorActionIs = "edit done"

    If bResult = BOOL_TRUE Then
        displayRangeStartPreserve = displayRangeStart
        displayRangeToPreserve = displayRangeStart + displayRangeDuration

        ' success, force a new analysis of the recorded sound
        TimerReload.Enabled = True
    End If
    
    Screen.MousePointer = vbDefault
    
    If ActiveSoundEditor1.GetSoundDuration > 0 Then editedIs = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundEditDone: " & Err.Number)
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
    asxStatusEditor.Caption = "Editing... " & nPercentage & "%"
    lblActivity.Caption = "Editing... " & nPercentage & "%"
     
    pgbVoiceEditor.Refresh
    asxStatusEditor.Refresh

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundEditPerc: " & Err.Number)
End Sub

Private Sub ActiveSoundEditor1_SoundEditStarted(ByVal nCommand As ACTIVESOUNDEDITORLib.enumSoundEditCommands)
On Error GoTo ErrorHandler

    asxStatusEditor.Caption = "Editing...  0%"
    editorActionIs = "edit"
    
    pgbVoiceEditor.value = 0
    pgbVoiceEditor.max = 100
    pgbVoiceEditor.Visible = True

    pgbVoiceEditor.Refresh
    asxStatusEditor.Refresh
    
    pctEditorActivity.Visible = True
    lblActivity.Caption = "Editing...  0%"
    pctEditorActivity.Refresh
    
    Screen.MousePointer = vbHourglass
    
    DoEvents

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundEditor1_SoundEditStarted: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingDuration(ByVal nDuration As Long)
On Error GoTo ErrorHandler

    asxRecordDisplay.Caption = ActiveSoundRecorder1.GetFormattedTime(nDuration, BOOL_TRUE, BOOL_TRUE) & "  "
    editorActionIs = "record"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ActiveSoundRecorder1_RecordingDuration: " & Err.Number)
End Sub

Private Sub ActiveSoundRecorder1_RecordingFinalizationDone(ByVal nResult As ACTIVESOUNDRECORDERLib.enumErrorCodes)
    'addLogEvent "RecordingFinalizationDone"
End Sub

Private Sub ActiveSoundRecorder1_RecordingFinalizationStarted()
    'addLogEvent "RecordingFinalizationStarted"
End Sub

Private Sub ActiveSoundRecorder1_RecordingAudibleData()
    'addLogEvent "RecordingAudibleData"
End Sub

Private Sub ActiveSoundRecorder1_RecordingPaused()
    'addLogEvent "RecordingPaused"
End Sub

'***********************************************************************************
'*** COMMON
'***********************************************************************************



'***********************************************************************************
'*** BUTTONS
'***********************************************************************************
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

    ActiveSoundEditor1.WaveformAnalyzer.ZoomToSelection BOOL_TRUE
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditZoomToSelection_Click: " & Err.Number)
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

' command buttons
Private Sub CommandPlay_Click()
On Error GoTo ErrorHandler
    
    If commandPlay.Visible = False Then Exit Sub
    
    If creatingPeek = True Then
        Call addLogEvent("can't record during peek creation")
        pctLeft.SetFocus
        Exit Sub
    End If
    
     Select Case editorActionIs
        Case "build waveform", "display waveform"
            Call addLogEvent("can't play during waveform build")
            pctLeft.SetFocus
            Exit Sub
        Case "edit"
            Call addLogEvent("can't play during edit")
            pctLeft.SetFocus
            Exit Sub
        Case "isrecording"
            Call addLogEvent("can't play during recording")
            pctLeft.SetFocus
            Exit Sub
        Case "saving"
            Call addLogEvent("can't play during save")
            pctLeft.SetFocus
            Exit Sub
        Case "loading"
            Call addLogEvent("can't play during loading")
            pctLeft.SetFocus
            Exit Sub
    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        Call addLogEvent("can't play during creating Teasers")
        pctLeft.SetFocus
        Exit Sub
    End If
   
    Call FaderCommandPFL(True)
    
    ActiveSoundEditor1.PlaySound
    Call LogWrite("Play from start", txtVoiceTitle.text, "")
    
    pctLeft.SetFocus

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
    
    If creatingPeek = True Then
        Call addLogEvent("can't play during peek creation")
        pctLeft.SetFocus
        Exit Sub
    End If
    
    Select Case editorActionIs
        
        Case "build waveform", "display waveform"
            Call addLogEvent("can't play during waveform build")
            pctLeft.SetFocus
            Exit Sub
        Case "edit"
            Call addLogEvent("can't play during edit")
            pctLeft.SetFocus
            Exit Sub
        Case "isrecording"
            Call addLogEvent("can't play during recording")
            pctLeft.SetFocus
            Exit Sub
        Case "saving"
            Call addLogEvent("can't play during save")
            pctLeft.SetFocus
            Exit Sub
        Case "loading"
            Call addLogEvent("can't play during loading")
            pctLeft.SetFocus
            Exit Sub
    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        Call addLogEvent("can't play during creating Teasers")
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    Call FaderCommandPFL(True)
      
    ' if a selection is available
    'If bSelectionAvailable = BOOL_TRUE Then
        If nBeginSelectionInMs < nEndSelectionInMs Then
            'Debug.Print "case 1"
            ' play selected range only
            ActiveSoundEditor1.PlaySoundRange nBeginSelectionInMs, nEndSelectionInMs
            Call LogWrite("Play selection", "from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to " & GetShortTime(nEndSelectionInMs / 1000), "")
        Else
            'Debug.Print "case 2"
            ActiveSoundEditor1.PlaySoundRange nBeginSelectionInMs, -1
            Call LogWrite("Play selection", "from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to the end", "")
        End If
    'End If
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandPlaySelection_Click: " & Err.Number)
End Sub

Private Sub CommandStop_Click()
On Error GoTo ErrorHandler
    
    Dim cTemporaryFile As String
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
     
    If editorActionIs = "play" Then
        ActiveSoundEditor1.StopSound
        
        Call FaderCommandPFL(False)
        
        Call LogWrite("play stopped", txtVoiceTitle.text & " temp: " & cTemporaryFile, "")
        
    ElseIf editorActionIs = "record" Then
        Call showWaveform("editor")
        
        Call stopRecording(False, defCreateTemporaryFile)
    Else
        ActiveSoundEditor1.StopSound
    End If
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandStop_Click: " & Err.Number)
End Sub

Private Sub stopRecording(calledFromFadeEditor As Boolean, createTemporaryFile As Integer)
On Error GoTo ErrorHandler
    
    If calledFromFadeEditor = False Then ActiveSoundRecorder1.Stop
        
    If calledFromFadeEditor = True Or createTemporaryFile = 1 Then
        ActiveSoundRecorder2.Stop
    End If
        
    Call LogWrite("Recording stopped", txtVoiceTitle.text & " temp: " & createTemporaryFile, "")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "stopRecording: " & Err.Number)
End Sub

Private Sub startRecording(calledFromFadeEditor As Boolean, appedMode As Integer, createTemporaryFile As Integer)
On Error GoTo ErrorHandler

    If calledFromFadeEditor = False Then
        ' create a fresh new recording session
        ActiveSoundRecorder1.SetRecordingMode REC_MODE_NEW
    End If
     
    If calledFromFadeEditor = True Or createTemporaryFile = 1 Then ActiveSoundRecorder2.SetRecordingMode REC_MODE_NEW
    
    ' start recording in memory
    If calledFromFadeEditor = False Then ActiveSoundRecorder1.StartFromInputDevice ""
    
    
    If calledFromFadeEditor = True Or createTemporaryFile = 1 Then
        temporaryFile = defLocalTMPPath & "rec" & Format(Now, "yymmdd-hhmmss") & ".mp3"
        ActiveSoundRecorder2.StartFromInputDevice temporaryFile
    End If
    
    Call LogWrite("Recording started", txtVoiceTitle.text & " temp: " & createTemporaryFile & " append: " & appedMode, "")
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "startRecording: " & Err.Number)
End Sub

Private Sub CommandStartRec_Click()
On Error GoTo ErrorHandler
    
    Dim cAppendMode As Integer
    
    If CommandStartRec.Visible = False Then Exit Sub
        
    If creatingPeek = True Then
        Call addLogEvent("can't record during peek creation")
        pctLeft.SetFocus
        Exit Sub
    End If
        
    Select Case editorActionIs
         Case "build waveform", "display waveform"
            Call addLogEvent("can't record waveform build")
            pctLeft.SetFocus
            Exit Sub
        Case "edit"
            Call addLogEvent("can't record during edit")
            pctLeft.SetFocus
            Exit Sub
        Case "play"
            Call addLogEvent("can't record during play")
            pctLeft.SetFocus
            Exit Sub
        Case "isrecording"
            Call addLogEvent("can't record during recording")
            pctLeft.SetFocus
            Exit Sub
        Case "saving"
            Call addLogEvent("can't record during save")
            pctLeft.SetFocus
            Exit Sub
        Case "loading"
            Call addLogEvent("can't record during loading")
            pctLeft.SetFocus
            Exit Sub
    End Select
    
    If creatingTeasers = True Or creatingUnderlay = True Then
        Call addLogEvent("can't record during creating Teasers")
        pctLeft.SetFocus
        Exit Sub
    End If
        
    If defNoticeOnUnsavedRecord = 1 And editedIs = True Then
        AfterEditedAction = "record"
        lblQuestion.Caption = sysMessages_receditor_question(0)
        pctQuestion.Visible = True
        DoEvents
        pctQuestion.ZOrder 0
        pctLeft.SetFocus
        Exit Sub
    End If
    'addLogEvent "rec"
    recordCalledFromFadeEditor = False ' obviously not called from FadeEditor
    
    Call showWaveform("recorder")
    
    If optRecMode(0).value = True Then
        ' new recording
        m_bRecAppendMode = False
        updatedVoice = False
        cAppendMode = 1
        
        Me.addLogEvent "" & currentLogin
        
        txtVoiceTitle.text = currentLogin & " voice " & Format(Now, "yyyy.mm.dd hh:mm:ss")
    ElseIf optRecMode(1).value = True Then
        ' set the flag for "append" mode
        m_bRecAppendMode = True
        cAppendMode = 0
        updatedVoice = True
    End If
    
    Call startRecording(False, cAppendMode, defCreateTemporaryFile)
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "CommandStartRec_Click: " & Err.Number)
End Sub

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
        Call addLogEvent("can't " & callerCommand & " during " & thisEditorActionIs)
        checkIsEditorActionOn = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIsEditorActionOn: " & Err.Number)
End Function

Private Function checkIsTeaserActionOn(callerCommand As String) As Boolean
On Error GoTo ErrorHandler
   
    If creatingTeasers = True Then
        Call addLogEvent("can't " & callerCommand & " during creating Teasers")
        checkIsTeaserActionOn = True
    End If
    
    If creatingUnderlay = True Then
        Call addLogEvent("can't " & callerCommand & " during creating Underlay")
        checkIsTeaserActionOn = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIsTeaserActionOn: " & Err.Number)
End Function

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
        addLogEvent "No selection(1): " & GetShortTime(nBeginSelectionInMs / 1000) & " " & GetShortTime(nEndSelectionInMs / 1000)
        ' no selection
        pctLeft.SetFocus
        Exit Sub
    End If
    
    ' check if we have simply selected a position (vertical dotted line)
    If nBeginSelectionInMs = nEndSelectionInMs Then
        addLogEvent "No selection(2): " & GetShortTime(nBeginSelectionInMs / 1000) & " " & GetShortTime(nEndSelectionInMs / 1000)
        ' no selection
        pctLeft.SetFocus
        Exit Sub
    End If
    
    Call LogWrite("Cut (cp/del)", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    
    ' copy the selected range into the clipboard
    cmdEditCopy_Click
    'Debug.Print "EditCopy " & Now
    DoEvents
    
    ' delete selected range
    cmdEditDeleteSel_Click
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

    ' copy the selected range into the clipboard
    ActiveSoundEditor1.CopyRangeToClipboard nBeginSelectionInMs, nEndSelectionInMs
    
    Call LogWrite("Copy", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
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
        addLogEvent "Paste: no sound in clipboard"
        Exit Sub
    End If
    
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    If bSelectionAvailable = BOOL_TRUE Then
        ' paste at the given position
        ActiveSoundEditor1.SetInsertPos nBeginSelectionInMs
    Else
        ' paste at position 0
        ActiveSoundEditor1.SetInsertPos 0
    End If
    
    ' set insert mode
    ActiveSoundEditor1.SetLoadingMode LOAD_MODE_INSERT
    
    ' paste clipboard contents
    If ActiveSoundEditor1.LoadSoundFromClipboard() <> ERR_NOERROR Then
        addLogEvent "Cannot paste from system clipboard"
        pctLeft.SetFocus
    End If
    
    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, nBeginSelectionInMs, nBeginSelectionInMs
    
    Call LogWrite("Paste", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    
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
    
    Call LogWrite("Undo", txtVoiceTitle.text, "")
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditUndo_Click: " & Err.Number)
End Sub

Private Sub cmdEditDeleteSel_Click()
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
        addLogEvent "Cannot delete range: " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
    End If
    
    'addLogEvent m_nMousePressPos & " " & nBeginSelectionInMs
    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, m_nMousePressPos, m_nMousePressPos
    
    Call LogWrite("Delete", txtVoiceTitle.text & " from: " & GetShortTime(nBeginSelectionInMs / 1000) & " to: " & GetShortTime(nEndSelectionInMs / 1000), "")
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEditDeleteSel_Click: " & Err.Number)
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
        DoEvents
        pctQuestion.ZOrder 0
        lblQuestion.Caption = sysMessages_receditor_question(0)
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If loadedFromPlayer = True Then ' And receditorLeft = 0   receditorLeft=0 means, that monitor is not in dual monitor mode
        remoteCommandIS = "|WSKPL|vohi|"
        sendCommandToPlayer
        setPosition (1)
    End If
    
    ' free the actual editing session
    ActiveSoundEditor1.CloseSound
    txtVoiceTitle.text = ""
    asxSelection(0).Caption = "00:00.00"
    asxSelection(1).Caption = "00:00.00"
    asxSelection(2).Caption = "00:00.00"
    
    editorActionIs = ""
    editedIs = False
    
    
    asxEditor(1).Caption = "00:00.00"
    
    ' reset display range
    displayRangeStartPreserve = 0
    
    ' set updatedvoice to false, preserve updating same voice after Player activities
    updatedVoice = False
    optRecMode(0).value = True
    
    'reset teaser
    pgbTeasers.Visible = False
    creatingTeasers = False
    ' reset teasermode
    Call ActiveSoundEditor1.SetLoadingRange(0, -1)
    ActiveSoundEditor1.WaveformAnalyzer.FreeMemory   'added 20110128
    
    Call LogWrite("OK", "", "")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdOK_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub cmdCloseOK_Click()
On Error GoTo ErrorHandler

    Dim soundPath As String
    
    pctQuestion.Visible = False
    editedIs = False
    
    Select Case AfterEditedAction
        Case "close"
            Call cmdOK_Click
        Case "record"
            Call CommandStartRec_Click
        Case "import"
            Call cmdImport_Click
        Case "updateexistingvoice"
            Call voiceUpdateVoiceDatabase(selVoiceID, txtVoiceTitle.text, ActiveSoundEditor1.GetSoundDuration(), "RecEditor felvétel módosítása")
            Call saveVoiceFile(selVoiceFile)

            btnSaveThisName.Enabled = True

            Call voiceFlexInit
            Call DataGetVoice(selvoiceGroupID)
            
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

Private Sub cmdApplyEffects_Click()
On Error GoTo ErrorHandler
    
    If checkIsEditorActionOn("apply effect") = True Or checkIsTeaserActionOn("apply effect") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    pctEffects.Visible = True
    pctEffects.ZOrder 0
    
    btnEff.Visible = True
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdApplyEffects_Click: " & Err.Number)
End Sub

Private Sub btnEff_Click()
On Error GoTo ErrorHandler
    
    If checkIsTeaserActionOn("eff button") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    Call cmdEffectsOK_Click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnEff_Click: " & Err.Number)
End Sub


Private Sub btnEffUndo_Click()
On Error GoTo ErrorHandler
    
    If checkIsTeaserActionOn("eff undo") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    Call LogWrite("Undo Effect (und)", "small btn", "")
    Call cmdEffectsUndo_Click
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnEffUndo: " & Err.Number)
End Sub

Private Sub selectFromCursorToBeginning()
On Error GoTo ErrorHandler
    
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, 0, m_nMousePressPos
    
    ' probably will delete selection set sursor to 0 after waveform analisys
    m_nMousePressPos = 0
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "selectFromCursorToBeginning: " & Err.Number)
End Sub

Private Sub selectFromCursorToEnd()
On Error GoTo ErrorHandler
    
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, m_nMousePressPos, -1
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "selectFromCursorToEnd: " & Err.Number)
End Sub

Private Sub cmdDeselect_Click()
On Error GoTo ErrorHandler
    
    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, 0, -1
    
    ' this opction is better, cursor will be in previous place
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, m_nMousePressPos, m_nMousePressPos
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdDeselect_Click: " & Err.Number)
End Sub

Private Sub cmdSelectMarkedSelection_Click()
On Error GoTo ErrorHandler
    
    Call CommandStop_Click
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, markerInPosition, markerOutPosition
    
    asxMarkInOut.Visible = False
    asxMarkerIn.Visible = False
    asxMarkerOut.Visible = False
    asxMarkerInOutSelection.Visible = False
    
    cmdSelectMarkedSelection.Visible = False
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdSelectMarkedSelection_Click: " & Err.Number)
End Sub

Private Sub SetMarkerInPosition()
On Error GoTo ErrorHandler
    
    markerInPosition = ActiveSoundEditor1.GetPlaybackPosition
    'markerOutPosition = ActiveSoundEditor1.GetSoundDuration
    
    asxMarkerIn.Caption = GetShortMSTime(markerInPosition / 1000)
    asxMarkerOut.Caption = GetShortMSTime(markerOutPosition / 1000)
    
    asxMarkInOut.Visible = True
    asxMarkerIn.Visible = True
    asxMarkerOut.Visible = True
    
    If markerOutPosition > markerInPosition Then
        asxMarkerInOutSelection.Caption = GetShortMSTime((markerOutPosition - markerInPosition) / 1000)
        asxMarkerInOutSelection.Visible = True
        cmdSelectMarkedSelection.Visible = True
    Else
        asxMarkerInOutSelection.Visible = False
        cmdSelectMarkedSelection.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SetMarkerInPosition: " & Err.Number)
End Sub

Private Sub SetMarkerOutPosition()
On Error GoTo ErrorHandler
    
    markerOutPosition = ActiveSoundEditor1.GetPlaybackPosition
    asxMarkerOut.Caption = GetShortMSTime(markerOutPosition / 1000)
    
    asxMarkInOut.Visible = True
    asxMarkerIn.Visible = True
    asxMarkerOut.Visible = True
    
    
    If markerOutPosition > markerInPosition Then
        asxMarkerInOutSelection.Caption = GetShortMSTime((markerOutPosition - markerInPosition) / 1000)
        asxMarkerInOutSelection.Visible = True
        cmdSelectMarkedSelection.Visible = True
    Else
        asxMarkerInOutSelection.Visible = False
        cmdSelectMarkedSelection.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SetMarkerInPosition: " & Err.Number)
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

Private Sub moveSelectionRight()
On Error GoTo ErrorHandler

    'ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_TRUE, startPos + 100, endPos + 100
    'addLogEvent "to right: " & startPos & " " & endPos
    
    ActiveSoundEditor1.WaveformAnalyzer.Scroll 500
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "moveSelectionRight: " & Err.Number)
End Sub

Private Sub optSelectedRange_Click(Index As Integer)
10    On Error GoTo ErrorHandler
          
20        If Index = 0 Then
30            btnEff.TextColor = &H80000009
40        Else
50            btnEff.TextColor = vbRed
60        End If
          
70        pctLeft.SetFocus
          
80    Exit Sub
ErrorHandler:
90        Call ErrorLogWrite("ERR", "optSelectedRange_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub cmdEffectsOK_Click()
On Error GoTo ErrorHandler
    
    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    Dim applyVolume As Integer
    
    
    If checkIsEditorActionOn("EffectsOK") = True Or checkIsTeaserActionOn("EffectsOK") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
    applyVolume = checkNumeric(txtInitialVolume.text)
    
    Bool_EffectProcessed = True
    
    If optSelectedRange(0).value = True Then
        'GetSelectedRange nBeginSelectionInMs, nEndSelectionInMs
        ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
        
        displayEffectRangeStartPreserve = nBeginSelectionInMs
        displayEffectRangeEndToPreserve = nEndSelectionInMs
        
        ' apply flat volume on selected range
        ActiveSoundEditor1.Effects.VolumeFlatApply nBeginSelectionInMs, nEndSelectionInMs, CHANNELS_BOTH, applyVolume, SCALE_LINEAR
    Else
        nEndSelectionInMs = -1
        ActiveSoundEditor1.Effects.VolumeFlatApply nBeginSelectionInMs, nEndSelectionInMs, CHANNELS_BOTH, applyVolume, SCALE_LINEAR
    End If
    
    btnEffUndo.Visible = True
    
    If applyVolume = 0 Then txtInitialVolume.text = 0
    
    Call LogWrite("Apply Effect", "set volume to: " & applyVolume, "")
    
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffectsOK_Click: " & Err.Number)
End Sub

Private Sub cmdEffectsUndo_Click()
On Error GoTo ErrorHandler
    
    If checkIsEditorActionOn("EffectsUndo") = True Or checkIsTeaserActionOn("EffectsUndo") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If

    
    Call LogWrite("Undo Effect (und)", "big button", "")
    ActiveSoundEditor1.UndoApply
    
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffectsUndo_Click: " & Err.Number)
End Sub

Private Sub cmdEffectsExit_Click()
On Error GoTo ErrorHandler

    pctEffects.Visible = False
    pctLeft.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdEffectsExit_Click: " & Err.Number)
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrorHandler
    
    If checkIsEditorActionOn("Import click") = True Or checkIsTeaserActionOn("Import click") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If editedIs = True Then
        AfterEditedAction = "import"
        lblQuestion.Caption = sysMessages_receditor_question(0)
        pctQuestion.Visible = True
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
        Call LogWrite("Import file", sFile, "")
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


'Private Sub cmdReload_Click()
'On Error GoTo ErrorHandler
'
'
'    If editorActionIs = "play" Or editorActionIs = "record" Then Exit Sub
'
'    If sFileExist(selVoiceFile) = False Then
'        Call addLogEvent("A fájl nem található")
'        Exit Sub
'    End If
'
'    updatedVoice = True
'
'    cmdReload.Visible = False
'    DoEvents
'    Call EditorLoadFile(selVoiceFile)
'    cmdReload.Visible = True
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "cmdReload_Click: " & Err.Number)
'End Sub
'
Private Sub cmdOpenVoice_Click()
On Error GoTo ErrorHandler
    
    
    'Debug.Print "open voice: " & selVoiceFile
    'Debug.Print editedIs
    If editedIs = True Then
        AfterEditedAction = "close"
        pctQuestion.Visible = True
        DoEvents
        pctQuestion.ZOrder 0
        lblQuestion.Caption = sysMessages_receditor_question(0)
        pctLeft.SetFocus
        Exit Sub
    End If
    
    'Debug.Print "after: " & selVoiceFile
    
    updatedVoice = True
    recordCalledFromFadeEditor = False
    
    selvoiceGroupID = selFlxVoiceGroupID
    selVoiceID = selFlxVoiceID
    selVoiceFile = selFlxVoiceFile
    selVoiceTitle = selFlxVoiceTitle
    txtVoiceTitle.text = selVoiceTitle
            
    Call setButton(cmdOpenVoice, False, btnColorGreen)
    
    Call EditorLoadFile(selVoiceFile)
    Call LogWrite("load voice", selFlxVoiceTitle & " ID: " & selVoiceID, "")
    'cmdReload.Visible = True
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdOpenVoice_Click: " & Err.Number & Erl)
End Sub

Private Function checkThisID(ID As Long, nowTime As Long) As String
On Error GoTo ErrorHandler
    
    Dim rs As adodb.Recordset
    Dim strCheck As String
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New adodb.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT " & defMetaData_00_Title & " FROM " & defTblVoice & " WHERE " & defVoiceID & " = " & ID & " AND " & defMetaData_03_RecordModifyDate & " < " & nowTime - 1, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If rs.RecordCount > 0 Then strCheck = Format(rs(0))
    
    rs.close
    Set rs = Nothing
    checkThisID = strCheck
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("Receditor", "checkThisID: " & Err.Number & Erl)
    Set rs = Nothing
End Function

Private Sub btnSaveThisName_Click()
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim soundFile As String
    
    Dim nowTime As Long
    Dim msLength As Long
    Dim checkOlderFile As String
   
    If checkIsEditorActionOn("Save this name") = True Or checkIsTeaserActionOn("Save this name") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If ActiveSoundEditor1.GetSoundDuration = 0 Then
        Call addLogEvent("Nincs mit elmenteni!")
        pctLeft.SetFocus
        Exit Sub
    End If
    
    btnSaveThisName.Enabled = False
    asxEditCondition.Caption = "saving: " & txtVoiceTitle.text
    DoEvents

    nowTime = NormalToUnix(Now)
    msLength = ActiveSoundEditor1.GetSoundDuration()
    
    If updatedVoice = True Then
        checkOlderFile = checkThisID(selVoiceID, nowTime)
        If Len(checkOlderFile) > 0 Then
            AfterEditedAction = "updateexistingvoice"
            lblQuestion.Caption = sysMessages_receditor_question(1) & checkOlderFile & "?"
            pctQuestion.Visible = True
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
        Call saveVoiceFile(selVoiceFile)
        Call LogWrite("SaveThisName", "ID: " & selVoiceID & " updated: yes " & txtVoiceTitle.text, "")
    Else
        soundID = voiceAddNewVoiceToDatabase(txtVoiceTitle.text, msLength, selvoiceGroupID, "RecEditor felvétel", 0)
            
        If soundID > 0 Then
            checkOlderFile = checkThisID(soundID, nowTime)
            If Len(checkOlderFile) > 0 Then
                Call MsgBox("A mentett hanganyag megeggyezik" & vbNewLine & _
                            " a korábban felvett " & checkOlderFile & " hanganyaggal!" & vbNewLine & _
                            "Mentéshez használja a Rádió gombok valamelyikét!", vbCritical, "Receditor")
                            
                btnSaveThisName.Enabled = True
                pgbVoiceEditor.Visible = False
                pctEditorActivity.Visible = False
                
                ' set this, to
                updatedVoice = True
                Exit Sub
            End If
            
            soundFile = GetTotalPath("V", soundID)
            Call saveVoiceFile(soundFile)
            Call LogWrite("SaveThisName", "ID: " & soundID & " new: yes " & txtVoiceTitle.text, "")
            
            selVoiceID = soundID
            selVoiceFile = soundFile
        End If
    End If
    
    btnSaveThisName.Enabled = True
    
    Call voiceFlexInit
    Call DataGetVoice(selvoiceGroupID)
    pctLeft.SetFocus
    
    ' set this, to
    updatedVoice = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("Receditor", "btnSaveThisName_Click: " & Err.Number & Erl)
    btnSaveThisName.Enabled = True
End Sub

Private Sub SaveTempFileToDatabase()
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim soundFile As String
    Dim soundPath As String
    Dim destDir As String
    
    Dim nowTime As Long
    Dim msLength As Long
    
    nowTime = NormalToUnix(Now)
    msLength = GetSoundMSLength(temporaryFile)
    
    soundID = voiceAddNewVoiceToDatabase(txtVoiceTitle.text, msLength, selvoiceGroupID, "RecEditor biztonsági felvétel", 0)
            
    soundFile = GetTotalPath("V", soundID)
    soundPath = get42SoundPath("V", soundID)
    destDir = ExtractPath(soundFile)

    If DirExists(destDir) = False Then
        CreateDir (destDir)
        addLogEvent destDir & " created"
    End If
    
    Call CopyFast(temporaryFile, soundFile, pgbVoiceEditor)
    Call LogWrite("SavePlayerVoice", "ID: " & soundID & " new: yes " & txtVoiceTitle.text, "")
    
    If recordCalledFromFadeEditor = True Then
        remoteCommandIS = "|WSKPL|voop|V|" & txtVoiceTitle.text & "|" & msLength & "|" & soundID & "|" & soundPath
        sendCommandToPlayer
    End If
            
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

    If checkIsEditorActionOn("Save to radio") = True Or checkIsTeaserActionOn("Save to radio") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If ActiveSoundEditor1.GetSoundDuration = 0 Then
        Call addLogEvent("Nincs mit elmenteni!")
        pctLeft.SetFocus
        Exit Sub
    End If

    btnSaveToRadio(Index).Enabled = False
    
    'asxEditCondition.Caption = "saving: " & txtVoiceTitle.text & " (" & btnSaveToRadio(Index).Caption & ")"
    DoEvents

    nowTime = NormalToUnix(Now)
    msLength = ActiveSoundEditor1.GetSoundDuration()
    radioOwn = checkNumeric(btnSaveToRadio(Index).Tag)
    soundID = voiceAddNewVoiceToDatabase(txtVoiceTitle.text & " (" & btnSaveToRadio(Index).Caption & ")", _
            msLength, selvoiceGroupID, "RecEditor felvétel", radioOwn)
    
    If soundID > 0 Then
        soundFile = GetTotalPath("V", soundID)
        Call saveVoiceFile(soundFile)
        
        Call LogWrite("Save to radio", "ID: " & soundID & " new: yes " & txtVoiceTitle.text & " (" & btnSaveToRadio(Index).Caption & ")", "")
        
        Call voiceFlexInit
        Call DataGetVoice(selvoiceGroupID)
        btnSaveToRadio(Index).BackColor = &HC0FFC0
    End If
    
    btnSaveToRadio(Index).Enabled = True
    pctLeft.SetFocus
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "btnSaveToRadio_Click: " & Err.Number & Erl)
    btnSaveToRadio(Index).Enabled = True
End Sub

Private Sub saveVoiceFile(FileName As String)
On Error GoTo ErrorHandler

    Dim nResampleFrequency As Long
    Dim nResampleChannels As Long
     
    Dim destDir As String
    
    destDir = ExtractPath(FileName)

    If DirExists(destDir) = False Then
        CreateDir (destDir)
        addLogEvent destDir & " created"
    End If
    
    nResampleFrequency = defEncoderSampleRate
    
    If defEncoderMode = 0 Then
        nResampleChannels = 2
    Else
        nResampleChannels = 1
    End If
    
    
    If defRecordEncodeMode = 1 Then
        ActiveSoundEditor1.EncodeFormats.FormatToUse = ENCODING_FORMAT_WAV
        ActiveSoundEditor1.EncodeFormats.WAV.EncodeMode = WAV_ENCODE_PCM_S16
    Else
        ActiveSoundEditor1.EncodeFormats.FormatToUse = ENCODING_FORMAT_MP3
        ActiveSoundEditor1.EncodeFormats.MP3.EncodeMode = MP3_ENCODE_PRESETS
        ActiveSoundEditor1.EncodeFormats.MP3.preset = MP3_PRESET_INSANE  'MP3_PRESET_STANDARD
    End If
    
    
    ' resample and export sound to the given file
    ActiveSoundEditor1.ExportToFile nResampleFrequency, nResampleChannels, _
                                            0, 0, -1, _
                                            FileName
    
    
Exit Sub
ErrorHandler:
    flxVoice.Enabled = True
    Call ErrorLogWrite("ERR", "saveVoiceFile: " & Err.Number & Erl)
End Sub

Private Sub btnExportSound_Click()
On Error GoTo ErrorHandler
    
    Dim selTitle As String
    Dim exportPath As String
    Dim thisExtension As String
    
    If sFileExist(selVoiceFile) = False Then Exit Sub
    
    btnExportSound.Enabled = False
    DoEvents
    
    exportPath = LCase(defExportPath & "\receditor\" & Format(Date, "yyyyMMdd") & "\")
    Call MakeSureDirectoryPathExists(exportPath)
    
    selTitle = convertData(txtVoiceTitle.text)
    thisExtension = GetSoundExtension(selVoiceFile)
    
    'MsgBox exportPath & selTitle
    
    Call CopyFast(selVoiceFile, exportPath & "\" & selTitle & "." & thisExtension, pgbVoiceEditor)
    'Call LogWrite("ExportFile", "ID: " & selVoiceID & " updated: yes " & selTitle, "")
    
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


'***********************************************************************************
'*** EDITOR timers
'***********************************************************************************
Private Sub TimerReload_Timer()
On Error GoTo ErrorHandler

    ' reset the timer
    TimerReload.Enabled = False
    
    'Debug.Print "TimerReload"
    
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
        ActiveSoundEditor1.CloseSound
        
        ' reset formatted strings
        'LabelRangeBegin.Caption = "00:00:00.000"
        'LabelRangeEnd.Caption = "00:00:00.000"
        'LabelRangeDuration.Caption = "00:00:00.000"
        asxSelection(0).Caption = "00:00.00"
        asxSelection(1).Caption = "00:00.00"
        asxSelection(2).Caption = "00:00.00"
        
        asxEditor(1).Caption = "00:00.00"
        
        Exit Sub
    End If
    
    asxEditor(1).Caption = Mid$(ActiveSoundEditor1.GetFormattedTime(nDurationInMs, BOOL_TRUE, BOOL_TRUE), 4, 8)
    asxEditor(1).Refresh
    
    DoEvents
        
    ' request full waveform analysis using default resolution
    ' (resolution chan be changed through the "Tools/Waveform analyzer settings" menu item)
    ActiveSoundEditor1.WaveformAnalyzer.AnalyzeFullSound
    

    
'    DoEvents
'
'    ' some debugging message
'    Dim nStoreMode As enumStoreModes
'    nStoreMode = ActiveSoundEditor1.GetStoreMode()
'    If nStoreMode = STORE_MODE_MEMORY_BUFFER Then
'        Debug.Print "Song loaded inside a memory buffer whose total size is " & ActiveSoundEditor1.GetMemorySize() & " bytes" & Chr$(13) & Chr$(10)
'    ElseIf nStoreMode = STORE_MODE_TEMP_FILE Then
'        Debug.Print "Song loaded inside a temporary file whose pathname is " & ActiveSoundEditor1.GetTempFilePathname()
'        Debug.Print "and whose size is " & ActiveSoundEditor1.GetTempFileSize() & " bytes" & Chr$(13) & Chr$(10)
'    End If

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

    Dim nPosition As Long
    nPosition = ActiveSoundEditor1.GetPlaybackPosition()
    
    Dim duration As Long

    ' check if we have a selected range
    Dim bSelectionAvailable As enumBoolean
    Dim nBeginSelectionInMs As Long
    Dim nEndSelectionInMs As Long
    
    ActiveSoundEditor1.WaveformAnalyzer.GetSelection bSelectionAvailable, nBeginSelectionInMs, nEndSelectionInMs
    
    duration = ActiveSoundEditor1.GetSoundDuration()
    
    Dim nFinalPosition As Long
    If Not bSelectionAvailable = BOOL_TRUE Then
        nFinalPosition = duration
    Else
        nFinalPosition = nEndSelectionInMs
    End If
    
    If nPosition > (duration - 1000) Then scrollCanStart = False
    
    'addLogEvent duration & " > " & nPosition + 1000
'    displayRangeEnd
    If nPosition > displayRangeEnd Then
        scrollCanStart = True
    Else
        scrollCanStart = False
    End If
    
    asxEditor(0).Caption = ActiveSoundEditor1.GetFormattedTime(nPosition, BOOL_FALSE, BOOL_TRUE)

    
    If nFinalPosition = 0 Then
        Exit Sub
    End If
    
    If scrollCanStart = True Then
        'ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange nPosition - displayRangeDuration + 1000, nPosition + 1000
        ActiveSoundEditor1.WaveformAnalyzer.SetDisplayRange nPosition - displayRangeDuration + displayRangeDuration, nPosition + displayRangeDuration
        'ActiveSoundEditor1.WaveformAnalyzer.Scroll 10
    End If
    
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TimerPlaybackPos_Timer: " & Err.Number)
End Sub

'***********************************************************************************
'***********************************************************************************
'*** RECORD
'***********************************************************************************
'***********************************************************************************
'***********************************************************************************
'*** SETTINGS
'***********************************************************************************

'Private Sub ComboInputDevices_Click()
'On Error GoTo ErrorHandler
'
'    If ActiveSoundRecorder1.RecorderChangeInputDevice(ComboInputDevices.ListIndex) = ERR_NOERROR Then
'        m_nCurrDeviceIndex = ComboInputDevices.ListIndex
'
'        ' update the input channels combo and the input formats combo
'        UpdateInputCombos
'    Else
'        addLogEvent ("The selected device is not accessible")
'        ComboInputDevices.ListIndex = m_nCurrDeviceIndex
'    End If
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ComboInputDevices_Click: " & Err.Number)
'End Sub
'
'Private Sub ComboInputChannels_Click()
'On Error GoTo ErrorHandler
'
'    Dim nInputDevice As Integer
'    Dim nInputChannel As Integer
'
'    nInputDevice = ComboInputDevices.ListIndex
'    nInputChannel = ComboInputChannels.ListIndex
'    ActiveSoundRecorder1.SetInputDeviceChannelDefault nInputDevice, nInputChannel
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ComboInputChannels_Click: " & Err.Number)
'End Sub

'Private Sub UpdateInputCombos()
'10    On Error GoTo ErrorHandler
'
'          Dim I As Integer
'
'          ' list the available input channels for the chosend input device
'          Dim nInputChannels As Integer
'
'20        nInputChannels = ActiveSoundRecorder1.GetInputDeviceChannelsCount(ComboInputDevices.ListIndex)
'30        ComboInputChannels.Clear
'40        For I = 0 To nInputChannels - 1
'              Dim strInputChannel As String
'50            strInputChannel = ActiveSoundRecorder1.GetInputDeviceChannelDesc(ComboInputDevices.ListIndex, I)
'60            ComboInputChannels.AddItem strInputChannel
'70        Next I
'
'          ' select the actual system default input channel for the chosen input device
'80        ComboInputChannels.ListIndex = ActiveSoundRecorder1.GetInputDeviceChannelDefault(ComboInputDevices.ListIndex)
'
'          ' enumerate the input formats supported by the current input device
'          'UpdateInputFormats
'
'90    Exit Sub
'ErrorHandler:
'100       Call ErrorLogWrite("receditor", "UpdateInputCombos: " & Err.Number & "  " & Err.Description)
'End Sub

'Private Sub UpdateInputFormats()
'    ' enumerate the input formats supported by the current input device
'    Dim nInputFormats As Integer
'    nInputFormats = ActiveSoundRecorder1.GetSupportedRecordFormatsCount(ComboInputDevices.ListIndex)
'    ComboInputFormats.Clear
'
'    If nInputFormats < 0 Then
'        OptionNativeFormat.Enabled = False
'        ComboInputFormats.Enabled = False
'        ComboInputFormats.AddItem "Enumerating..."
'    ElseIf nInputFormats = 0 Then
'        OptionNativeFormat.Enabled = False
'        ComboInputFormats.Enabled = False
'        ComboInputFormats.AddItem "None"
'    Else
'        OptionNativeFormat.Enabled = True
'        If OptionNativeFormat.Value = True Then
'            ComboInputFormats.Enabled = True
'        Else
'            ComboInputFormats.Enabled = False
'        End If
'        For I = 0 To nInputFormats - 1
'            Dim strInputFormat As String
'            strInputFormat = ActiveSoundRecorder1.GetSupportedRecordFormatDesc(ComboInputDevices.ListIndex, I)
'
'            ' discard frequencies higher than 48000 Hz, not well supported by OggEnc encoder
'            Dim strFrequency As String
'            strFrequency = left(strInputFormat, 6)
'            Dim nFrequency As Long
'            nFrequency = strFrequency
'            If nFrequency <= 48000 Then
'                ComboInputFormats.AddItem strInputFormat
'            End If
'        Next I
'    End If
'    ComboInputFormats.ListIndex = 0
'End Sub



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

'Private Sub TimerReload_Timer()
'On Error GoTo ErrorHandler

'    ' reset the timer
'    TimerReload.Enabled = False
'
'    ' display updated sound duration
'    Dim nDuration As Long
'    nDuration = ActiveSoundEditor1.GetSoundDuration()
'    LabelTotalDuration.Caption = ActiveSoundEditor1.GetFormattedTime(nDuration, BOOL_TRUE, BOOL_TRUE)
'    LabelTotalDuration.Refresh
'
'    ' check if the song was loaded from a previous recording session
'    If ActiveSoundRecorder1.RecordedSound.GetDuration() > 0 Then
'        ' free recorder contents
'        ActiveSoundRecorder1.RecordedSound.FreeMemory
'    End If
'
'    Dim nDurationInMs As Long
'    nDurationInMs = ActiveSoundEditor1.GetSoundDuration()
'    If nDurationInMs = 0 Then
'        ' the whole song was deleted, let's free all
'        ActiveSoundEditor1.CloseSound
'
'        ' reset formatted strings
'        LabelRangeBegin.Caption = "00:00:00.000"
'        LabelRangeEnd.Caption = "00:00:00.000"
'        LabelRangeDuration.Caption = "00:00:00.000"
'        LabelSelectionBegin.Caption = "00:00:00.000"
'        LabelSelectionEnd.Caption = "00:00:00.000"
'        LabelSelectionDuration.Caption = "00:00:00.000"
'        LabelTotalDuration.Caption = "00:00:00.000"
'
'        Exit Sub
'    End If
'
'    DoEvents
'
'    ' request full waveform analysis using different resolutions depending upon the song's duration
'    ' remember that the higher the resolution, the slower the time required to perform it
'    Dim nResolution As enumAnalyzerResolutions
'    If nDurationInMs <= 5000 Then
'        ' less than 5 seconds
'        nResolution = WAVEANALYZER_RES_MAXIMUM
'    ElseIf nDurationInMs > 5000 And nDurationInMs <= 10000 Then
'        ' between 5 and 10 seconds
'        nResolution = WAVEANALYZER_RES_HIGH
'    ElseIf nDurationInMs > 10000 And nDurationInMs <= 300000 Then
'        ' between 10 seconds and 5 minutes
'        nResolution = WAVEANALYZER_RES_MIDDLE
'    Else
'        ' above 5 minutes
'        nResolution = WAVEANALYZER_RES_LOW
'    End If
'
'    ' get the actual analyzer settings
'    Dim settings As WAVEFORM_ANALYZER_SETTINGS
'    ActiveSoundEditor1.WaveformAnalyzer.GetGraphicalSettings VarPtr(settings)
'
'    ' apply the new resolution
'    settings.nResolution = nResolution
'    ActiveSoundEditor1.WaveformAnalyzer.SetGraphicalSettings VarPtr(settings)
'
'    ' start waveform analysis
'    ActiveSoundEditor1.WaveformAnalyzer.AnalyzeFullSound
'
'    DoEvents
'
'    ' some debugging message
'    Dim nStoreMode As enumStoreModes
'    nStoreMode = ActiveSoundEditor1.GetStoreMode()
'    If nStoreMode = STORE_MODE_MEMORY_BUFFER Then
'        Debug.Print "Song loaded inside a memory buffer whose total size is " & ActiveSoundEditor1.GetMemorySize() & " bytes" & Chr$(13) & Chr$(10)
'    ElseIf nStoreMode = STORE_MODE_TEMP_FILE Then
'        Debug.Print "Song loaded inside a temporary file whose pathname is " & ActiveSoundEditor1.GetTempFilePathname()
'        Debug.Print "and whose size is " & ActiveSoundEditor1.GetTempFileSize() & " bytes" & Chr$(13) & Chr$(10)
'    End If
'Exit Sub
'ErrorHandler:
    'Call ErrorLogWrite("ERR", ": " & Err.Number)
'End Sub


'***********************************************************************************
'***********************************************************************************
'** DATABASE
'***********************************************************************************
'***********************************************************************************

Public Sub getRadiosTo2Buttons()
On Error GoTo ErrorHandler
   
    Dim rs As adodb.Recordset
    
    Dim radioNr As Integer
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New adodb.Recordset
    rs.Open "SELECT * FROM " & defTblRadios, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
   
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        DoEvents
        frmReceditor.btnSaveToRadio(radioNr).Caption = rs(defRadioShTitle)
        frmReceditor.btnSaveToRadio(radioNr).Tag = rs(defRadioID)
        frmReceditor.btnSaveToRadio(radioNr).Enabled = True
        radioNr = radioNr + 1
        rs.MoveNext
    Loop

    rs.close
    Set rs = Nothing
    
    CloseConnection "structure", False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "getRadiosTo2Buttons: " & Err.Number)
    Set rs = Nothing
End Sub


Private Sub tmrUnload_Timer()
On Error GoTo ErrorHandler

    unloadTime = unloadTime + 1
    If unloadTime > 1 Then
        tmrUnload.Enabled = False
        unloadNow
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrUnload_Timer" & Err.Number)
End Sub

Private Sub unloadNow()
On Error GoTo ErrorHandler
    
    Dim Form As Form
    
    Call frmReceditor.disableTimers
    CloseConnection "songs", True

    For Each Form In Forms
        Unload Form
        Set Form = Nothing
    Next Form

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "unloadNow" & Err.Number)
End Sub

Private Sub txtLogEvents_DblClick()
On Error GoTo ErrorHandler
    
    txtLogEvents.text = ""
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtLogEvents_DblClick" & Err.Number)
End Sub

Private Sub txtVoiceTitle_LostFocus()
On Error GoTo ErrorHandler
    
    txtVoiceTitle.Locked = True
    txtVoiceTitle.BackColor = &H8000000F
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_LostFocus" & Err.Number)
End Sub

Private Sub txtVoiceTitle_Click()
On Error GoTo ErrorHandler

    txtVoiceTitle.Locked = False
    txtVoiceTitle.BackColor = vbWhite

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_Click" & Err.Number)
End Sub

Private Sub txtVoiceTitle_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrorHandler
    
    
    If KeyAscii = 27 Then
        txtVoiceTitle.Locked = True
        txtVoiceTitle.BackColor = &H8000000F
    ElseIf KeyAscii = 13 Then
        txtVoiceTitle.Locked = True
        txtVoiceTitle.BackColor = &H8000000F
    
        Call btnSaveThisName_Click
    End If
    
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtVoiceTitle_KeyPress" & Err.Number)
End Sub

Private Sub txtVoiceTitle_Change()
On Error GoTo ErrorHandler
    
'    If txtVoiceTitle.BackColor <> &HFFFFC0 Then Exit Sub
'
'    Dim lRow As Long
'    Dim searchString As String
'    Dim selText As String
'    Dim selBackColor As Long
'    Dim selForeColor As Long
'    Dim foundCount As Integer
'
'    searchString = UCase(Trim(txtVoiceTitle.text))
'    If Len(searchString) < 2 Then Exit Sub
'
'    With flxVoice
'        .Redraw = False
'        For lRow = 1 To .Rows - 1
'            ' reset match
'            .TextMatrix(lRow, 48) = "X"
'        Next lRow
'
'        For lRow = 1 To .Rows - 1
'            ' performer
'            selText = UCase(.TextMatrix(lRow, 0))
'            If Len(selText) > 0 Then
'                If InStr(selText, searchString) > 0 Then
'                    selBackColor = vbGreen
'                    selForeColor = vbBlack
'                    foundCount = foundCount + 1
'                    .TextMatrix(lRow, 48) = foundCount
'                Else
'                    selBackColor = sSourceUnSelectedBgColor
'                    selForeColor = sSourceUnSelectedFgColor
'                End If
'                .Col = 0
'                .Row = lRow
'                .CellBackColor = selBackColor
'                .CellForeColor = selForeColor
'            End If
'
'            ' title
'            selText = UCase(.TextMatrix(lRow, 1))
'            If Len(selText) > 0 Then
'                If InStr(selText, searchString) > 0 Then
'                    selBackColor = vbGreen
'                    selForeColor = vbBlack
'                    foundCount = foundCount + 1
'                    .TextMatrix(lRow, 48) = foundCount
'                Else
'                    selBackColor = sSourceUnSelectedBgColor
'                    selForeColor = sSourceUnSelectedFgColor
'                End If
'                .Col = 1
'                .Row = lRow
'                .CellBackColor = selBackColor
'                .CellForeColor = selForeColor
'            End If
'
'            ' version
'            selText = UCase(.TextMatrix(lRow, 2))
'            If Len(selText) > 0 Then
'                If InStr(selText, searchString) > 0 Then
'                    selBackColor = vbGreen
'                    selForeColor = vbBlack
'                    foundCount = foundCount + 1
'                    .TextMatrix(lRow, 48) = foundCount
'                Else
'                    selBackColor = sSourceUnSelectedBgColor
'                    selForeColor = sSourceUnSelectedFgColor
'                End If
'                .Col = 2
'                .Row = lRow
'                .CellBackColor = selBackColor
'                .CellForeColor = selForeColor
'            End If
'
'        Next lRow
'
'        .Row = 1
'        .RowSel = .Rows - 1
'        .Col = 48
'        .Sort = flexSortStringAscending
'        .TopRow = 1
'        .Redraw = True
'    End With

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "txtRecordSearch_Change: " & Err.Number)
End Sub

Private Sub cboVoiceGroups_Click()
On Error GoTo ErrorHandler
    
    Call voiceFlexInit
    Call DataGetVoice(cboVoiceGroups.ItemData(cboVoiceGroups.ListIndex))
    selvoiceGroupID = cboVoiceGroups.ItemData(cboVoiceGroups.ListIndex)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : txtVoiceTitle_KeyPress" & Err.Number)
End Sub

Private Sub btnAddToPlayer_Click()
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim soundTitle As String
    Dim soundFile As String
    Dim soundMSlength As Long
    
    If checkIsEditorActionOn("add to player") = True Or checkIsTeaserActionOn("add to player") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
    With flxVoice
        soundID = checkLongNumeric(.TextMatrix(.RowSel, 3))
        soundTitle = .TextMatrix(.RowSel, 1)
    End With
    
    soundFile = GetTotalPath("V", soundID)
    
    If sFileExist(soundFile) = True Then
        soundMSlength = GetSoundMSLength(soundFile)
        
        If loadedFromPlayer = True Then
            remoteCommandIS = "|WSKPL|vopl|" & soundID & "|" & soundTitle & "|" & soundMSlength
            sendCommandToPlayer
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : btnAddToPlayer_Click" & Err.Number)
End Sub

Private Sub flxVoice_Click()
On Error GoTo ErrorHandler
    
    selScroll = "voicelist"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : flxVoice_Click" & Err.Number)
End Sub



Private Sub flxVoice_DblClick()
On Error GoTo ErrorHandler
    
    selScroll = "voicelist"
    
    'if btnAddToPlayer.Visible = True
    
    If editedIs = True Then
        AfterEditedAction = "close"
        pctQuestion.Visible = True
        DoEvents
        pctQuestion.ZOrder 0
        lblQuestion.Caption = sysMessages_receditor_question(0)
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If checkIsEditorActionOn("open with dblclick") = True Or checkIsTeaserActionOn("open with dblclick") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    If sFileExist(selFlxVoiceFile) = False Then
        
        Exit Sub
    End If
    
    updatedVoice = True
    recordCalledFromFadeEditor = False
     
    'Debug.Print selVoiceID
    
    selvoiceGroupID = selFlxVoiceGroupID
    selVoiceID = selFlxVoiceID
    selVoiceFile = selFlxVoiceFile
    selVoiceTitle = selFlxVoiceTitle
    txtVoiceTitle.text = selVoiceTitle
            
    Call setButton(cmdOpenVoice, False, btnColorGreen)
    
    Call EditorLoadFile(selVoiceFile)
    Call LogWrite("load voice", selFlxVoiceTitle & " ID: " & selVoiceID, "")
    'cmdReload.Visible = True
    pctLeft.SetFocus

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : flxVoice_DblClick" & Err.Number)
End Sub


Private Sub flxVoice_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim soundID As Long
    Dim selFile As String
    Dim soundExist As Boolean
    Dim prevRow As Long
    
    If checkIsEditorActionOn("PFL") = True Or checkIsTeaserActionOn("PFL") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    With flxVoice
        btnAddToPlayer.top = (.CellTop + .top) / Screen.TwipsPerPixelY
        btnPFL.top = btnAddToPlayer.top
        
        soundID = checkLongNumeric(.TextMatrix(.RowSel, 3))
        selFile = GetTotalPath("V", soundID)
        
        If soundID > 0 Then
            If sFileExist(selFile) = True Then
                selFlxVoiceGroupID = cboVoiceGroups.ItemData(cboVoiceGroups.ListIndex)
                selFlxVoiceID = soundID
                selFlxVoiceFile = selFile
                selFlxVoiceTitle = .TextMatrix(.RowSel, 1)
            
                Call setButton(cmdOpenVoice, True, btnColorGreen)
                If loadedFromPlayer = True Then btnAddToPlayer.Visible = True
                
                soundExist = True
            Else
                Call setButton(cmdOpenVoice, False, btnColorGreen)
                btnAddToPlayer.Visible = False
            End If
        Else
            Call setButton(cmdOpenVoice, False, btnColorGreen)
            btnAddToPlayer.Visible = False
        End If
        
    
        If Button = 2 Then
            If soundExist = True Then
                Call playPFL("voices", "V", soundID, selFile, selFlxVoiceTitle, 100, 0)
            Else
            
            End If
        Else
            Call offPFL
    
            prevRow = sSourceRowVoices
            sSourceRowVoices = .RowSel
            Call colorSSourceVoicesRecEditor(flxVoice, prevRow, sSourceRowVoices, 0, 2)
            
            'Call colorSSource(prevRow, sSourceRowVoices, flxVoice)
            'sSourceDrag = True
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : flxVoice_MouseDown" & Err.Number)
End Sub

Private Sub flxVoice_Scroll()
On Error GoTo ErrorHandler

    If btnAddToPlayer.Visible = True Then btnAddToPlayer.Visible = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : flxVoice_Scroll" & Err.Number)
End Sub

Private Sub colorSSource(prevRow As Integer, nowRow As Integer, grid As MSHFlexGrid)
On Error GoTo ErrorHandler

    With grid
        If prevRow < .Rows Then
            .Row = prevRow
            .Col = 0: .CellBackColor = sSourceUnSelectedBgColor: .CellForeColor = sSourceUnSelectedFgColor
            .Col = 1: .CellBackColor = sSourceUnSelectedBgColor: .CellForeColor = sSourceUnSelectedFgColor
            .Col = 2: .CellBackColor = sSourceUnSelectedBgColor: .CellForeColor = sSourceUnSelectedFgColor
            .Col = 3: .CellBackColor = sSourceUnSelectedBgColor: .CellForeColor = sSourceUnSelectedFgColor
        End If
        
        .Row = nowRow
        .Col = 0: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = sSourceSelectedFgColor
        .Col = 1: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = sSourceSelectedFgColor
        .Col = 2: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = sSourceSelectedFgColor
        .Col = 3: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = sSourceSelectedFgColor
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSource: " & "  " & Err.Description & " prev" & prevRow & " now" & nowRow)
    Resume ExitFromSub
End Sub

'***********************************************************************************
'** VOICE RECORDER - MAIN BUTTONS
'***********************************************************************************
Private Sub cmdTabSelect_Click(Index As Integer)
On Error GoTo ErrorHandler
                
    Call setTopdisplay(Index)
    
     
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdTabSelect_Click: " & Err.Number)
    Resume ExitFromSub
End Sub

'****************************************************************************************************************
'****************************************************************************************************************
'*** RECORDER SERVER WINSOCK
'****************************************************************************************************************
'****************************************************************************************************************
Private Sub wskRecorderReceive_ConnectionRequest(Index As Integer, ByVal requestID As Long)
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim freeIndex As Integer

    For i = 1 To 50
        If IsControlInArray(wskRecorderReceive, i) = False Then
            freeIndex = i
            Exit For
        End If
    Next i

    Load wskRecorderReceive(freeIndex)
    wskRecorderReceive(freeIndex).LocalPort = 3910
    wskRecorderReceive(freeIndex).Accept requestID

    'addLogEvent "request: " & requestID

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "wskRecorderReceive_ConnectionRequest: " & Err.Description)
End Sub

Private Sub wskRecorderReceive_DataArrival(Index As Integer, ByVal bytesTotal As Long)
On Error GoTo ErrorHandler

    Dim strData As String
    Dim strDataHeader As String
    Dim strDataPort As String
    Dim strDataTitle As String
    
    Dim voiceValues() As String
    Dim logValues() As String
    Dim clxValues() As String
    Dim teaserValues() As String
    
    wskRecorderReceive(Index).GetData strData
    strDataHeader = Left$(strData, 12)
    strDataPort = Mid$(strData, 13, 4)
    strDataTitle = Mid$(strData, 18)
    
    
    
    remotePort = checkNumeric(strDataPort)
    Select Case Right$(strDataPort, 1)
        Case 1
            asxRemoteRadio.Caption = "station: " & UCase(btnSaveToRadio(0).Caption)
        Case 2
            asxRemoteRadio.Caption = "station: " & UCase(btnSaveToRadio(1).Caption)
        Case 3
            asxRemoteRadio.Caption = "station: " & UCase(btnSaveToRadio(2).Caption)
        Case 4
            asxRemoteRadio.Caption = "station: " & UCase(btnSaveToRadio(3).Caption)
        Case 5
            asxRemoteRadio.Caption = "MULTI"
        Case Else
            asxRemoteRadio.Caption = "OLD"
    End Select
    
    addLogEvent "port is: " & remotePort
    
    If remotePort < 3901 Or remotePort > 3905 Then
        Call ErrorLogWrite("ERR", "Incorrect version of Player")
    End If
    
    'addLogEvent strData
    
    Select Case strDataHeader
        Case "|WSKPL|vbco|"
            Call addLogEvent("Player connected: " & asxRemoteRadio.Caption)
        ' record started from fadestart
        Case "|WSKPL|vrec|"
            If loadedFromPlayer = True Then setPosition (0)
            
            If strDataTitle = "1" Then
                Call addLogEvent("FadeStart: record ON")
                Call CommandStartRec_Click
            Else
                Call addLogEvent("FadeStart: record OFF")
                Call CommandStop_Click
            End If
        
        ' record started from fadeeditor (silent)
        Case "|WSKPL|vrsi|"
            
            If strDataTitle = "1" Then
                Call addLogEvent("Player fadeEditor: record ON")
                recordCalledFromFadeEditor = True
                txtVoiceTitle.text = currentLogin & " player " & Format(Now, "yyyy.mm.dd hh:mm:ss")
'                If Me.ActiveSoundRecorder2.RecordedSound.GetDuration > 0 Then
'                    MsgBox Me.ActiveSoundRecorder2.RecordedSound.GetDuration
'
'                End If
               ' ActiveSoundRecorder2.sto
                addLogEvent Me.ActiveSoundRecorder2.RecordedSound.GetDuration
                ActiveSoundRecorder2.Stop
                Call startRecording(True, 0, 1)
            Else
                Call addLogEvent("Player fadeEditor: record OFF")
                Call stopRecording(True, 1)
            End If
            
        Case "|WSKPL|vbsh|"
            If loadedFromPlayer = True Then Call setPosition(0)
        
        Case "|WSKPL|vbhi|"
            If loadedFromPlayer = True Then Call setPosition(1)
        
        Case "|WSKPL|opef|"
            If loadedFromPlayer = True Then Call setPosition(0)
            recordCalledFromFadeEditor = True
            updatedVoice = True
            
            logValues = Split(strDataTitle, "|")
            selVoiceID = checkLongNumeric(logValues(0))
            selVoiceTitle = logValues(1)
            txtVoiceTitle.text = selVoiceTitle
            selVoiceFile = GetTotalPath("V", selVoiceID)
            Call addLogEvent(selVoiceFile)
            Call EditorLoadFile(selVoiceFile)
            
        Case "|WSKPL|user|"
            'Call addLogEvent(strDataTitle)
            logValues = Split(strDataTitle, "|")
            currentLogin = logValues(0)
            currentUser = logValues(1)
            currentUserID = checkNumeric(logValues(2))
            currentVoiceGroupID = checkLongNumeric(getAvailableElementString(logValues, 3))
            
            If currentVoiceGroupID > 0 Then
                Call addLogEvent("set voice group to: " & GetItemData(cboVoiceGroups, currentVoiceGroupID))
                Call SelectItemData(cboVoiceGroups, currentVoiceGroupID)
                selvoiceGroupID = currentVoiceGroupID
            End If
            
            Call addLogEvent("set user to: " & currentUser)
            
            lblStatusInfo.Caption = "       " & currentUser
        
        Case "|WSKPL|vbex|"
            addLogEvent "exit recorder"
            Call btnClose_Click
            
        Case "|WSKPL|clxs|"
            addLogEvent "set clx"
            clxValues = Split(strDataTitle, "|")
            asxCLXCompTitle.Caption = clxValues(0)
            
            clxCompFlexInit
            With flxCLXComp
                .TextMatrix(1, 1) = clxValues(1): .TextMatrix(1, 2) = checkLongNumeric(clxValues(5)): .TextMatrix(1, 3) = GetSoundMSLength(GetTotalPath("S", checkLongNumeric(clxValues(5))))
                .TextMatrix(2, 1) = clxValues(2): .TextMatrix(2, 2) = checkLongNumeric(clxValues(6)): .TextMatrix(2, 3) = GetSoundMSLength(GetTotalPath("S", checkLongNumeric(clxValues(6)))): .TextMatrix(2, 4) = checkNumeric(clxValues(9))
                .TextMatrix(3, 1) = clxValues(3): .TextMatrix(3, 2) = checkLongNumeric(clxValues(7)): .TextMatrix(3, 3) = GetSoundMSLength(GetTotalPath("S", checkLongNumeric(clxValues(7))))
            End With
            
            Call cmdTabSelect_Click(4)
            btnTeaserCreate.Enabled = True
            
        Case "|WSKPL|teas|"
            Dim where As Integer
            addLogEvent "set teaser"
            teaserValues = Split(strDataTitle, "|")
            With flxTeasers
                where = .Rows - 1
                .AddItem ""
                .TextMatrix(where, 1) = Replace$(teaserValues(0), vbNewLine, " - ")
                .TextMatrix(where, 2) = teaserValues(1)
                .TextMatrix(where, 3) = checkLongNumeric(teaserValues(2))
                .TextMatrix(where, 4) = checkLongNumeric(teaserValues(3))
                .TextMatrix(where, 5) = checkLongNumeric(teaserValues(4))
                .TextMatrix(where, 6) = checkLongNumeric(teaserValues(5))
            End With
            teaserFileExist = False
            Call cmdTabSelect_Click(4)
    Case Else
        addLogEvent "unknown sck request"
    End Select
    
    Call wskRecorderReceive_Close(Index)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "wskVoiceRecorder_DataArrival : " & Err.Number & "  " & Err.Description)
End Sub

Private Sub wskRecorderReceive_Close(Index As Integer)
On Error GoTo ErrorHandler
    
    'addLogEvent "Recorder close"
    wskRecorderReceive(Index).close
    Unload wskRecorderReceive(Index)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "wskRecorderReceive_Close: " & Err.Description)
End Sub


Private Sub wskRecorderReceive_Error(Index As Integer, ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
On Error GoTo ErrorHandler
    
    addLogEvent Description
    Call wskRecorderReceive_Close(Index)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "wskRecorderReceive_Error : " & Err.Number & "  " & Description)
End Sub

'****************************************************************************************************************
'****************************************************************************************************************
'*** RECORDER SEND WINSOCK
'****************************************************************************************************************
'****************************************************************************************************************
Public Sub sendCommandToPlayer()
On Error GoTo ErrorHandler
    
    If toLogEvents = True Then addLogEvent "try connecting to " & remotePort
    
    wskRecorderSend.close
    wskRecorderSend.Connect "localhost", remotePort

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "sendCommandToPlayer : " & Err.Number & "  " & Err.Description)
End Sub

Private Sub wskRecorderSend_Connect()
On Error GoTo ErrorHandler
    
    If toLogEvents = True Then addLogEvent "connected: " & remoteCommandIS
    
    'If wskRecorderSend.State = sckConnected Then
        wskRecorderSend.SendData remoteCommandIS
    'End If
    
    'If remoteCommandIS = "|WSKPL|vocl|" Then unloadNow
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "wskRecorderSend_Connect : " & Err.Number & "  " & Err.Description)
End Sub

Private Sub wskRecorderSend_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
On Error GoTo ErrorHandler
    
    addLogEvent Description
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "wskRecorderSend_Error : " & Err.Description & "  " & Err.Description)
End Sub


'Private Sub wskServer_DataArrival(ByVal bytesTotal As Long)
'On Error GoTo ErrorHandler
'
'    Dim strData As String
'    Dim strDataHeader As String
'
'    wskServer.GetData strData
'    strDataHeader = Left$(strData, 12)
'
'    Select Case strDataHeader
'        Case ""
'
'        Case Else
'            'WriteLog "Recorder: unknown sck request"
'    End Select
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "wskServer_DataArrival: " & Err.Description & "  " & strDataHeader)
'End Sub
'
'Private Sub wskRecEditor_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
'On Error GoTo ErrorHandler
'
'    Dim errString As String
'
'    errString = "Recorder server error: " & wskRecEditor.RemoteHostIP & " " & Description
'
'    'WriteLog errString
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "wskRecEditor_Error: " & errString)
'End Sub
'
'Private Sub wskRecEditor_Close()
'On Error GoTo ErrorHandler
'
'    wskRecEditor.close
'    wskRecEditor.Listen
'    'btnNetwork(13).BackColor = &H404040
'    'btnNetwork(13).TextColor = &H808080
'    'setPlayerHeight (0)
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "wskServer_Close: " & Err.Description)
'End Sub


'***********************************************************************************
'** FADERSTART
'***********************************************************************************
Public Sub FaderCommandPFL(thisStatus As Boolean)
On Error GoTo ErrorHandler
        
    If loadedFromPlayer = False Then Exit Sub
        
    If thisStatus = True Then
        remoteCommandIS = "|WSKPL|ipfl|" & 1
        sendCommandToPlayer
        Call addLogEvent("FadeStart: PFL IN")
    Else
        remoteCommandIS = "|WSKPL|ipfl|" & 0
        sendCommandToPlayer
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "FaderCommandPFL" & Err.Number & "  " & Err.Description)
End Sub

'***********************************************************************************
'** COMMON STUFFS
'***********************************************************************************
Public Sub addLogEvent(logText As String)
On Error GoTo ErrorHandler
    
    If Len(txtLogEvents.text) > 3000 Then txtLogEvents.text = ""
    
    txtLogEvents.text = txtLogEvents.text & vbCrLf & logText
    txtLogEvents.SelStart = Len(txtLogEvents)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addLogEvent :" & Err.Number & "  " & Err.Description)
End Sub

Private Sub asxStatusInfo_Click(Index As Integer)
    If Len(errorIs) > 0 Then
        asxStatusInfo(1).BackColor = &H404040
        Call MsgBox(errorIs, vbCritical, "Recorder")
    End If
End Sub

Private Sub btnMinimise_Click()
On Error GoTo ErrorHandler
    
    Dim lStyle As Long
    
    If loadedFromPlayer = False Then
        lStyle = GetWindowLong(hWnd, GWL_STYLE) Or WS_SYSMENU
        
        SetWindowLong hWnd, GWL_STYLE, lStyle
        Me.WindowState = vbMinimized
    Else
        Call cmdOK_Click
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnMinimise_Click: " & Err.Number)
End Sub

Private Sub btnClose_Click()
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    Dim Form As Form
    
    If loadedFromPlayer = False Then
        ans = MsgBox(sysMessages_common_question(1), vbOKCancel + vbQuestion, defApplicationName)
        
        If ans = vbOK Then
           Call frmReceditor.disableTimers
           CloseConnection "songs", True
            
            For Each Form In Forms
                Unload Form
                Set Form = Nothing
            Next Form
        End If
    Else
        remoteCommandIS = "|WSKPL|vocl|"
        sendCommandToPlayer
        tmrUnload.Enabled = True
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnClose_Click " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume Next
End Sub

Private Sub optRecMode_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If Index = 0 Then
        updatedVoice = False
    Else
        updatedVoice = True
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "optEncodeMode_Click: " & Err.Number)
End Sub

Private Sub optEncodeMode_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If formLoaded = False Then Exit Sub
    
    defRecordEncodeMode = Index
    Call sWriteINI("Record", "EncMode", str(defRecordEncodeMode))
    
    If defRecordEncodeMode = 1 Then
        ActiveSoundRecorder1.EncodeFormats.ForRecording = ENCODING_FORMAT_WAV
    Else
        ActiveSoundRecorder1.EncodeFormats.ForRecording = ENCODING_FORMAT_MP3
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "optEncodeMode_Click: " & Err.Number)
End Sub

Private Sub chkNoticeOnUnsavedRecord_Click()
On Error GoTo ErrorHandler
    
    If formLoaded = False Then Exit Sub
    
    defNoticeOnUnsavedRecord = setCheckBox(chkNoticeOnUnsavedRecord)
    
    Call sWriteINI("Record", "NoticeOnUnsaved", str(defNoticeOnUnsavedRecord))
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkNoticeOnUnsavedRecord_Click: " & Err.Number)
End Sub

Private Sub chkCreateTemporaryFile_Click()
On Error GoTo ErrorHandler

    If formLoaded = False Then Exit Sub
    
    defCreateTemporaryFile = setCheckBox(chkCreateTemporaryFile)
    Call sWriteINI("Record", "TemporaryFile", str(defCreateTemporaryFile))
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkCreateTemporaryFile_Click: " & Err.Number)
End Sub


Private Sub optWaveColor_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If formLoaded = False Then Exit Sub
    
    Dim settings As WAVEFORM_ANALYZER_SETTINGS
    
    defRecordDisplayColor = Index
    
    Call sWriteINI("Layout", "WFcolor", str(defRecordDisplayColor))
    
    If defRecordDisplayColor = 0 Then
        settings.colorWaveLine = &HFFFF00
    Else
        settings.colorWaveLine = &H80FF&
    End If
    
    ' apply the new settings
    ActiveSoundEditor1.WaveformAnalyzer.SetGraphicalSettings VarPtr(settings)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "optWaveColor_Click: " & Err.Number)
End Sub

Private Sub cboInList_Click()
On Error GoTo ErrorHandler
    
    If formLoaded = False Then Exit Sub
    
    If cboInList.ListIndex = -1 Then cboInList.ListIndex = 0
    
    defRecorderShowItemCount = cboInList.ItemData(cboInList.ListIndex)
    Call sWriteINI("Record", "InList", str(defRecorderShowItemCount))

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboInList_Click: " & Err.Number)
End Sub

Private Sub btnReset_Click()
On Error GoTo ErrorHandler
    
    editedIs = False
    creatingPeek = False
    editorActionIs = "reset"
    ActiveSoundRecorder1.Stop
    ActiveSoundRecorder2.Stop
    
    ActiveSoundEditor1.StopSound
    ActiveSoundEditor1.CloseSound
    Call FaderCommandPFL(False)
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnReset_Click: " & Err.Number)
End Sub


'*************************************************************************************************
'*************************************************************************************************
'*** TEASERS
'*************************************************************************************************
'*************************************************************************************************
Private Sub flxCLXComp_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selID As Long
    Dim selFile As String
    Dim prevRow As Integer
    
    With flxCLXComp
        
        btnTeaserDeleteSong.Enabled = False
        
        If Button = 2 Then
            selID = checkLongNumeric(.TextMatrix(.RowSel, 2))
            
            If selID = 0 Then Exit Sub
            
            btnPFLCLXComp.top = .CellTop + .top
            selFile = GetTotalPath("S", selID)
            
            If sFileExist(selFile) = True Then
                Call playPFL("clxcomp", "S", 0, selFile, .TextMatrix(.RowSel, 1), 100, 0)
            Else

            End If
        Else
            Call offPFL
    
            prevRow = sSourceRowCLXComp
            sSourceRowCLXComp = .RowSel
            Call colorSSource(prevRow, sSourceRowCLXComp, flxCLXComp)
            'sSourceDrag = True
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : flxCLXComp_MouseDown" & Err.Number)
End Sub

Private Sub flxTeasers_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim prevRow As Integer
    Dim selFile As String
    
    If checkIsEditorActionOn("PFL teaser") = True Or checkIsTeaserActionOn("PFL teaser") = True Then
        pctLeft.SetFocus
        Exit Sub
    End If
    
    
    With flxTeasers
        selFile = .TextMatrix(.RowSel, 2)
        If sFileExist(selFile) = True Then
            teaserFileExist = True  ' global value
            btnTeaserDeleteSong.Enabled = True
        Else
            btnTeaserDeleteSong.Enabled = False
        End If
        
        If Button = 2 Then
            btnPFLTeaser.top = .CellTop + .top
            
            If teaserFileExist = True Then
                Call playPFL("teasers", "D", 0, selFile, .TextMatrix(.RowSel, 0), 100, checkLongNumeric(.TextMatrix(.RowSel, 3)) / 1000)
            Else
            
            End If
        Else
            Call offPFL
    
            prevRow = sSourceRowTeasers
            sSourceRowTeasers = .RowSel
            Call colorSSource(prevRow, sSourceRowTeasers, flxTeasers)
            'sSourceDrag = True
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Receditor : flxTeasers_MouseDown" & Err.Number)
End Sub

Private Sub btnTeaserNew_Click()
On Error GoTo ErrorHandler
    
    If creatingTeasers = True Or creatingUnderlay = True Then Exit Sub
    
    clxCompFlexInit
    asxCLXCompTitle.Caption = "CLX összeállítás"
    
    teaserFlexInit
    
    btnTeaserDeleteSong.Enabled = False
    btnTeaserPosition.Enabled = False
    
    btnTeaserCreate.BackColor = &H8000000F
    btnTeaserCreate.Enabled = False
    
    Call LogWrite("TEASER/HOOK", "clear all", "")
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnTeaserNew_Click: " & Err.Number)
End Sub

Private Sub btnTeaserDeleteSong_Click()
On Error GoTo ErrorHandler
    
    If creatingTeasers = True Or creatingUnderlay = True Then Exit Sub
    
        
    Call LogWrite("TEASER/HOOK", "remove " & flxTeasers.TextMatrix(flxTeasers.RowSel, 1), "")

    flxTeasers.RemoveItem flxTeasers.RowSel
    teaserFileExist = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnTeaserDeleteSong_Click: " & Err.Number)
End Sub

Private Sub btnTeaserPosition_Click()
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim teaserPositionsSet As Boolean
    
    If creatingTeasers = True Or creatingUnderlay = True Then Exit Sub
    
    With flxTeasers
        If m_nMousePressPos > 0 Then
            .TextMatrix(.RowSel, 0) = "T"
            .TextMatrix(.RowSel, 7) = m_nMousePressPos
            .Row = .RowSel
            .Col = .RowSel
            .CellBackColor = vbBlue
            '.ForeColor = vbBlack
        End If
        
        Call LogWrite("TEASER/HOOK", "set position " & .TextMatrix(.RowSel, 1) & " to: " & GetShortTime(m_nMousePressPos / 1000), "")
        
        ' check if is all set
        teaserPositionsSet = True
        For lRow = 0 To .Rows - 1
            If Len(.TextMatrix(lRow, 1)) > 0 And Len(.TextMatrix(lRow, 0)) = 0 Then teaserPositionsSet = False
        Next lRow
    End With
    
    If teaserPositionsSet = True Then
        btnTeaserCreate.Enabled = True
        btnTeaserCreate.BackColor = &HC0FFC0
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnTeaserPosition_Click: " & Err.Number)
End Sub


Private Sub btnTeaserCreate_Click()
10    On Error GoTo ErrorHandler
          
          Dim lRow As Integer
          Dim i As Integer
          
          If creatingTeasers = True Or creatingUnderlay = True Then Exit Sub
          
          Call LogWrite("TEASER/HOOK", "create teaser", "")
          
20        Erase teaserArray()
          
30        With flxCLXComp
40            If checkLongNumeric(.TextMatrix(1, 2)) > 0 Then
50                ReDim Preserve teaserArray(0)
60                teaserArray(0) = .TextMatrix(1, 0) & "|" & GetTotalPath("S", checkLongNumeric(.TextMatrix(1, 2))) & "|0|" & .TextMatrix(1, 3) & "|-1|-1|0"
70                i = i + 1
80            End If
90        End With
          
          
100       With flxTeasers
110           For lRow = 0 To .Rows - 1
120               If Len(.TextMatrix(lRow, 1)) > 0 Then
130                   If Len(.TextMatrix(lRow, 0)) > 0 Then
140                       ReDim Preserve teaserArray(i)
150                       teaserArray(i) = .TextMatrix(lRow, 1) & "|" & .TextMatrix(lRow, 2) & "|" & .TextMatrix(lRow, 3) & "|" & .TextMatrix(lRow, 4) & "|" & .TextMatrix(lRow, 5) & "|" & .TextMatrix(lRow, 6) & "|" & .TextMatrix(lRow, 7)
160                       i = i + 1
170                   End If
180               End If
190           Next lRow
200       End With
          
210       With flxCLXComp
220           If checkLongNumeric(.TextMatrix(3, 2)) > 0 Then
230               ReDim Preserve teaserArray(i)
240               teaserArray(i) = .TextMatrix(3, 0) & "|" & GetTotalPath("S", checkLongNumeric(.TextMatrix(3, 2))) & "|0|" & .TextMatrix(3, 3) & "|-1|-1|-1"
250           End If
260       End With
          
270       pgbTeasers.min = 0
          pgbTeasers.value = 0
          
280       If (Not teaserArray) = True Then
290           teaserMaxIndex = -1
300       Else
310           teaserMaxIndex = UBound(teaserArray)
320           pgbTeasers.max = UBound(teaserArray) + 1
330       End If
          
340       teaserIndex = 0
350       teaserLengthPrevious = 0
          
360       If Len(flxCLXComp.TextMatrix(2, 1)) > 0 Then
370           pgbTeasers.Visible = True
380           teaserIndex = -1
390           creatingTeasers = False
400           creatingUnderlay = True
410           teaserLengthBeforeMix = ActiveSoundEditor1.GetSoundDuration
420           Call mixUnderlay(GetTotalPath("S", flxCLXComp.TextMatrix(2, 2)), flxCLXComp.TextMatrix(2, 4))
430       Else
450          creatingUnderlay = False
460          If teaserMaxIndex > -1 Then
                 pgbTeasers.Visible = True
470              creatingTeasers = True
480              Call insertNextTeaser(0)
490          End If
500       End If
       
510   Exit Sub
ErrorHandler:
520       Call ErrorLogWrite("ERR", "btnTeaserCreate_Click: " & Err.Description & " " & Erl)
End Sub

Private Sub tmrTeasers_Timer()
    Call insertNextTeaser(teaserIndex)
    tmrTeasers.Enabled = False
End Sub

Private Sub tmrReduceToRange_Timer()
    tmrReduceToRange.Enabled = False
    ActiveSoundEditor1.WaveformAnalyzer.SetSelection BOOL_FALSE, 0, teaserLengthBeforeMix
    ActiveSoundEditor1.ReduceToRange 0, teaserLengthBeforeMix
End Sub

Private Sub fillTeaserExamples()
    Dim where As Integer
    With flxTeasers
        where = .Rows - 1
        .AddItem "T1", where
        .TextMatrix(where, 1) = "Song1"
        .TextMatrix(where, 2) = "Z:\FORTUNA\DATA-SONGS\D0125500\D0125529.rad"
        .TextMatrix(where, 3) = 5000
        .TextMatrix(where, 4) = 10000
        .TextMatrix(where, 5) = 15000
        .TextMatrix(where, 6) = 20000
        .TextMatrix(where, 7) = 3487   'pos
        
        where = .Rows - 1
        .AddItem "T2", where
        .TextMatrix(where, 1) = "Song2"
        .TextMatrix(where, 2) = "Z:\FORTUNA\DATA-SONGS\D0125500\D0125545.rad"
        .TextMatrix(where, 3) = 5000
        .TextMatrix(where, 4) = 10000
        .TextMatrix(where, 5) = 15000
        .TextMatrix(where, 6) = 20000
        .TextMatrix(where, 7) = 5325   'pos
        
        where = .Rows - 1
        .AddItem "T3", where
        .TextMatrix(where, 1) = "Song3"
        .TextMatrix(where, 2) = "Z:\FORTUNA\DATA-SONGS\D0125400\D0125491.rad"
        .TextMatrix(where, 3) = 5000
        .TextMatrix(where, 4) = 10000
        .TextMatrix(where, 5) = 15000
        .TextMatrix(where, 6) = 20000
        .TextMatrix(where, 7) = 7637   'pos
    End With
    
    btnTeaserCreate.Enabled = True
End Sub

Private Sub insertNextTeaser(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim teaserFile As String
    Dim teaserStart As Long
    Dim teaserEnd As Long
    Dim insertPosition As Long
    
    Dim thisTeaserArray() As String
    
    thisTeaserArray = Split(teaserArray(Index), "|")
    
    teaserFile = thisTeaserArray(1)
    teaserStart = checkLongNumeric(thisTeaserArray(2))
    teaserEnd = checkLongNumeric(thisTeaserArray(3))
    insertPosition = checkLongNumeric(thisTeaserArray(6))
    
    
    pgbTeasers.value = Index + 1
    
    Call ActiveSoundEditor1.SetLoadingRange(teaserStart, teaserEnd)
    
    If insertPosition = -1 Then
        ActiveSoundEditor1.SetLoadingMode LOAD_MODE_APPEND
    Else
        insertPosition = insertPosition + teaserLengthPrevious
        ActiveSoundEditor1.SetInsertPos insertPosition
        ActiveSoundEditor1.SetLoadingMode LOAD_MODE_INSERT
    End If

    If ActiveSoundEditor1.LoadSound(teaserFile) <> ERR_NOERROR Then
        MsgBox "Cannot load file " & teaserFile
        Exit Sub
    Else
        teaserLengthPrevious = teaserLengthPrevious + (teaserEnd - teaserStart)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "insertNextTeaser: " & Err.Number)
End Sub

Public Function convert50To100(oldVolume As Integer) As Integer
On Error GoTo ErrorHandler
    
    convert50To100 = (100 * oldVolume) / 50
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "convert50To100: " & Err.Number)
End Function


Public Function SetVolume(volume As Integer) As Integer
On Error GoTo ErrorHandler

        Dim newVolume  As Integer
        Dim coeff As Single
         
        newVolume = 50
        
        If volume > 10 Then
            convert50To100 (50)
            Exit Function
        End If
        
        If volume < -6 Then
            newVolume = 10
        ElseIf volume = -6 Then
            newVolume = 18
        ElseIf volume = -5 Then
            newVolume = 24
        ElseIf volume = -4 Then
            newVolume = 30
        ElseIf volume = -3 Then
            newVolume = 33
        ElseIf volume = -2 Then
            newVolume = 36
        ElseIf volume = -1 Then
            newVolume = 40
        ElseIf volume = 0 Then
            newVolume = 50
        ElseIf volume = 1 Then
            newVolume = 65
        ElseIf volume = 2 Then
            newVolume = 80
        ElseIf volume = 3 Then
            newVolume = 90
        ElseIf volume > 3 Then
            newVolume = 100
        End If
        
        SetVolume = convert50To100(newVolume)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "SetVolume: " & Err.Number & "  vol: " & volume)
    SetVolume = 100
End Function

Private Sub mixUnderlay(underlayFile As String, underlayVolume As Integer)
On Error GoTo ErrorHandler
    
    Dim totalLength As String
    Dim newVolume As Integer
    
    totalLength = ActiveSoundEditor1.GetSoundDuration
    newVolume = SetVolume(underlayVolume)   ' convert 50 base volume to 100 base
    
    ' set the mixing parameters
    'ActiveSoundEditor1.SetMixingPos 0, totalLength
    ActiveSoundEditor1.SetMixingParams BOOL_FALSE, BOOL_TRUE, 100, newVolume, SCALE_LINEAR
    
    ' set loading in "mix" mode
    'ActiveSoundEditor1.SetLoadingRange 0, totalLength
    ActiveSoundEditor1.SetLoadingMode LOAD_MODE_MIX
      
    ' start loading from the given file
    If ActiveSoundEditor1.LoadSound(underlayFile) <> ERR_NOERROR Then
        MsgBox "Cannot load file " & underlayFile & " due to error " & getMMS_ErrorDescription(ActiveSoundEditor1.LastError)
        Exit Sub
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "mixUnderlay: " & Err.Description & " " & Erl)
End Sub

'*************************************************************************************************
'*************************************************************************************************
'*** COMMON
'*************************************************************************************************
'*************************************************************************************************


Private Sub createWaveForm(toDestroy As Boolean)
On Error GoTo ErrorHandler
    
    If toDestroy = True Then
        ActiveSoundEditor1.WaveformAnalyzer.Destroy
        ActiveSoundEditor1.WaveformAnalyzer.FreeMemory
    End If
    
    ' create the waveform analyzer (always call this function on the end of the form's Load routine)
    ActiveSoundEditor1.WaveformAnalyzer.Create cntLeftHolder.hWnd, Picture1.ScaleLeft, Picture1.ScaleTop, Picture1.ScaleWidth, Picture1.ScaleHeight
    
    ' get the actual analyzer settings
    Dim settings As WAVEFORM_ANALYZER_SETTINGS
    ActiveSoundEditor1.WaveformAnalyzer.GetGraphicalSettings VarPtr(settings)

    ' hide the bottom scrollbar
    settings.bScrollbarVisibleBottom = False
    settings.colorRulersBackground = &H808080 '
    settings.colorRulersLines = &H8000000F '&H808080
    settings.colorRulersText = vbWhite '&H8000000F '&H808080
    
    settings.nWavePositionLineType = LINE_MODE_SOLID
    settings.nStereoVisualizationMode = STEREO_MODE_CHANNELS_MIXED
    
    optWaveColor(defRecordDisplayColor).value = True
    If defRecordDisplayColor = 0 Then
        settings.colorWaveLine = &HFFFF00
    Else
        settings.colorWaveLine = &H80FF&
    End If
    
    settings.bRulerTimeVisibleTop = False
    
    ' apply the new settings
    ActiveSoundEditor1.WaveformAnalyzer.SetGraphicalSettings VarPtr(settings)
    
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
    
    addLogEvent "show: " & whichWaveform
    
    If whichWaveform = "editor" Then
        Picture1.Visible = False
        ActiveSoundRecorder1.Waveform.Show BOOL_FALSE
    ElseIf whichWaveform = "recorder" Then
        ActiveSoundEditor1.WaveformAnalyzer.Show BOOL_FALSE
        Picture1.Visible = True
        Picture1.ZOrder 0
        DoEvents
        ActiveSoundRecorder1.Waveform.Show BOOL_TRUE
        DoEvents
        ActiveSoundEditor1.WaveformAnalyzer.FreeMemory   ' added 20110128
    End If
    
    DoEvents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "showWaveform: " & Err.Description & " " & Erl)
End Sub

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
On Error GoTo ErrorHandler

    Dim NewValue As Long
    Dim Lstep As Single

    Lstep = 1
    
    Select Case selScroll
        Case "editor"
            If Rotation > 0 Then
                If cmdEditZoomIn.Enabled = True Then cmdEditZoomIn_Click
            Else
                If cmdEditZoomOut.Enabled = True Then Call cmdEditZoomOut_Click
            End If
    
        Case "voicelist"
           With flxVoice
                If .Rows < 5 Then Exit Sub
                If Rotation > 0 Then
                    NewValue = .TopRow - Lstep
                    If NewValue < 1 Then
                        NewValue = 1
                    End If
                Else
                    NewValue = .TopRow + Lstep
                    If NewValue > .Rows - 1 Then
                        NewValue = .Rows - 1
                    End If
                End If
                .TopRow = NewValue
            End With
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "News flx MouseScroll: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub


Private Sub InitializeSoundCards()
On Error GoTo ErrorHandler
    
    Dim initErrString As String
    
    Call BASS_Free
    
    ' 10ms update period
    Call BASS_SetConfig(BASS_CONFIG_UPDATEPERIOD, 100) '50)
    'defRecorderSndCrdPFL
    
    'Initialize output for Track 1 44100hz, stereo, 16 bits
    If BASS_Init(defRecorderSndCrdPFL, 44100, 0, Me.hWnd, 0) = BASSFALSE Then
        initErrString = "Can't initialize digital sound system: Track1 ID is " & defRecorderSndCrdPFL
    End If
    
    If Len(initErrString) > 0 Then
        MsgBox "Ellenõrizze a hangkártya beállításokat a 42AdminTools programban!" & defRecorderSndCrdPFL
        Call ErrorLogWrite("CATCH-ERR", "InitializeSoundCards index: " & initErrString)
    End If

    ' buffer size = update period + 'minbuf'
    Call BASS_SetConfig(BASS_CONFIG_BUFFER, 1000)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "InitializeSoundCards: " & Err.Number & "  " & Err.Description)
End Sub

' key functions
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    'Call addLogEvent("" & KeyCode & " " & Shift)

    Select Case KeyCode
        Case vbKeyControl
            controlPressed = True
        Case vbKeyDelete
            Call cmdEditCut_Click
        Case vbKeyUp
            cmdEditZoomIn_Click
        Case vbKeyDown
            cmdEditZoomOut_Click
        Case vbKeyX
            If controlPressed = True Then Call cmdEditCut_Click
        Case vbKeyC
            If controlPressed = True Then
                Call cmdEditCopy_Click
            ElseIf Shift = 1 Then
                If cmdDeselect.Enabled = True Then Call cmdDeselect_Click
            End If
        Case vbKeyV
            If controlPressed = True Then Call cmdEditPasteInsert_Click
        Case vbKeyZ
            If controlPressed = True Then Call cmdEditUndo_Click
        Case vbKeyI
            If controlPressed = True Then
                SetMarkerInPosition
            ElseIf Shift = 1 Then
                shiftAndKeyPressed_I = True
            End If
        Case vbKeyO
            If controlPressed = True Then
                SetMarkerOutPosition
            ElseIf Shift = 1 Then
                If shiftAndKeyPressed_I = True Then
                    Call cmdSelectMarkedSelection_Click
                End If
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
                txtVoiceTitle.BackColor = &H8000000F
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
        Case vbKeyEscape
            Call cmdOK_Click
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
    
    'asxStatusEditor.Caption = KeyAscii
    
    'Debug.Print "editorActionIs: " & editorActionIs
    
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
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_KeyPress: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Resize()
On Error GoTo ErrorHandler

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_Resize: " & Err.Description & " " & Erl)
End Sub

Private Sub Form_Initialize()
On Error GoTo ErrorHandler
    

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Initialize: " & Err.Number)
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrorHandler

    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_Unload: " & Err.Number)
End Sub

Private Sub Form_Paint()
On Error GoTo ErrorHandler
    
    If waveformLoaded = False Then
        waveformLoaded = True
        Call createWaveForm(False)
        'addLogEvent "paint: " & Now
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_Paint: " & Err.Number)
End Sub


Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    ' this forces form to change captionbar
    Me.Caption = "RecEditor"
    Me.ScaleMode = 3
    
   
    setCaptionsRecEditor
    
    Call readIniCommon
    
    If loadedFromPlayer = True Then
        Me.Left = receditorLeft * Screen.TwipsPerPixelX
        Me.width = receditorWidth * Screen.TwipsPerPixelX
        Me.height = receditorHeight * Screen.TwipsPerPixelY
        
        'MsgBox Screen.height - Me.height & " " & receditorTop ' * Screen.TwipsPerPixelY
        
        If receditorLeft = 0 Then
            Me.top = Screen.height - Me.height ' cause receditorTop * Screen.TwipsPerPixelY gaves bad result
        Else
            Me.top = receditorTop * Screen.TwipsPerPixelY ' no problem in dual monitor mode
        End If
    
        cntLeftHolder.width = receditorLeftWidth
        cntRightHolder.Left = cntLeftHolder.width
        cntRightHolder.width = receditorRightWidth

        'by default,
        remotePort = 3901 + defPortLift_Receditor
        
        Call addLogEvent("Player say's he's: " & remotePort)

    Else
        Me.Left = 0
        Me.width = Screen.width
        Me.height = 6780
        Call setLayoutReceditorStandalone(Screen.width / Screen.TwipsPerPixelY)
    End If
    
    Set TimerPlaybackPos = New ccrpTimer

    With TimerPlaybackPos
      .EventType = TimerPeriodic
      .Interval = 10
      .Stats.Frequency = 20
      .Enabled = False
      'Set .Notify = Me
    End With
    
    asxRemoteRadio.Caption = ""
    asxRemoteRadio.BackColor = &H404040
    asxStatusInfo(1).BackColor = &H404040
     
    setReceditorColor
    setLayoutReceditor
    
    ActiveSoundEditor1.InitEditor Me.hWnd
     
    lblStatusInfo.Caption = "       " & currentUser
    Call readINIRecorder
    Call readINIModeCommon
    
    
    wskRecorderReceive(0).LocalPort = 3910
    wskRecorderReceive(0).Listen
     
    getRadiosTo2Buttons
    
    GetVoiceGroups
    
    If currentVoiceGroupID > 0 Then
        Call SelectItemData(cboVoiceGroups, currentVoiceGroupID)
        selvoiceGroupID = currentVoiceGroupID
    Else
        Call SelectItemData(cboVoiceGroups, 0)
        selvoiceGroupID = 0
    End If
    
    With cboInList
        .AddItem "20": .ItemData(.NewIndex) = 20
        .AddItem "50": .ItemData(.NewIndex) = 50
        .AddItem "100": .ItemData(.NewIndex) = 100
        .AddItem "200": .ItemData(.NewIndex) = 200
        .AddItem "400": .ItemData(.NewIndex) = 400
        .AddItem "600": .ItemData(.NewIndex) = 600
        .AddItem "800": .ItemData(.NewIndex) = 800
    End With
    
    Call SelectItemData(cboInList, defRecorderShowItemCount)
    
    Call voiceFlexInit
    Call DataGetVoice(selvoiceGroupID)
    
    Call setTopdisplay(0)
    cntButtonHolder_Main.ZOrder 0
    
    'editor
    ' init the control
    ActiveSoundRecorder1.InitRecorder Me.hWnd, defRecorderSndCrd, defRecorderInput
    ActiveSoundRecorder1.SetInputDeviceChannelDefault defRecorderSndCrd, defRecorderInput

    ActiveSoundRecorder2.InitRecorder Me.hWnd, defRecorderSndCrd, defRecorderInput
    ActiveSoundRecorder2.SetInputDeviceChannelDefault defRecorderSndCrd, defRecorderInput
    ActiveSoundRecorder2.EncodeFormats.ForRecording = ENCODING_FORMAT_MP3
    ActiveSoundRecorder2.EncodeFormats.MP3.EncodeMode = MP3_ENCODE_PRESETS
    ActiveSoundRecorder2.EncodeFormats.MP3.preset = MP3_PRESET_INSANE

  
    If defRecordEncodeMode = 1 Then
        optEncodeMode(1).value = True
        ActiveSoundRecorder1.EncodeFormats.ForRecording = ENCODING_FORMAT_WAV
        ActiveSoundRecorder1.EncodeFormats.ForExporting = ENCODING_FORMAT_WAV
    Else
        optEncodeMode(0).value = True
        ActiveSoundRecorder1.EncodeFormats.ForRecording = ENCODING_FORMAT_MP3
        ActiveSoundRecorder1.EncodeFormats.ForExporting = ENCODING_FORMAT_MP3
        ActiveSoundRecorder1.EncodeFormats.MP3.EncodeMode = MP3_ENCODE_PRESETS
        ActiveSoundRecorder1.EncodeFormats.MP3.preset = MP3_PRESET_INSANE
    End If
    
    Call setCheckBoxValue(chkNoticeOnUnsavedRecord, defNoticeOnUnsavedRecord)
    Call setCheckBoxValue(chkCreateTemporaryFile, defCreateTemporaryFile)
    
    clxCompFlexInit
    teaserFlexInit

    optRecMode(0).value = True

    ' create the Vu Meter bands for the recorder
    ActiveSoundRecorder1.VUMeter.Create 0

    ' enable undo operation
    ActiveSoundEditor1.UndoEnable BOOL_TRUE

    m_nMousePressPos = 0
    
    pgbVoiceEditor.ZOrder 0
    
    pctEffects.Visible = False
    
    ' idle time is 20 min
    mvarIdleTime = 600000
    
    tmrMain.Interval = 1000
    tmrMain.Enabled = True
    
    formLoaded = True
    
    Call BASS_RecordFree
    If (BASS_RecordInit(defRecorderSndCrd) = 0) Then
        Call addLogEvent("Can' initialize record soundcard")
    Else
        Call BASS_RecordSetDevice(defRecorderSndCrd)
    End If
    
    
    If App.LogMode = 0 Then
        'cmdCheckPlayerConnection.Visible = True
    Else
        cmdCheckPlayerConnection.Visible = False
    End If
    
    txtVoiceTitle.Locked = True
    
    'fillTeaserExamples

    Call LogWrite("Program started", defAppBuild, "")

    If defScrollable = 1 And App.LogMode <> 0 Then Call WheelHook(Me)

    Call SetSilenceErrorMode
    Call SetUnhandledExceptionFilter(AddressOf MyExceptionHandler)
    
    receditorAppLoaded = True
    
    btnConnMode(0).Caption = defAdoMode
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Load" & Err.Number & "  " & Err.Description & " " & Erl)
    Resume Next
End Sub

Public Sub disableTimers()
On Error Resume Next
    
    TimerDisplayWaveform.Enabled = False
    TimerReload.Enabled = False
    tmrMain.Enabled = False
    TimerPlaybackPos.Enabled = False
    TimerRecordingDone.Enabled = False
    tmrUnload.Enabled = False
    
End Sub

