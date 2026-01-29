VERSION 5.00
Object = "{6F714D43-E4EF-11D4-93EF-00D0D7032099}#7.1#0"; "amp3dj.ocx"
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frm42MetaData 
   Caption         =   "Media Asset Management"
   ClientHeight    =   11115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   22695
   Icon            =   "frm42MetaData.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   11115
   ScaleWidth      =   22695
   Begin VB.Frame fraMetadataProgressbar 
      BackColor       =   &H00000080&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   1095
      Left            =   6120
      TabIndex        =   278
      Top             =   4680
      Visible         =   0   'False
      Width           =   5415
      Begin CCRProgressBar6.ccrpProgressBar pgbMetadata 
         Height          =   255
         Left            =   240
         Top             =   600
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
      Begin VB.Label lblMetadataProgressAction 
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
         TabIndex        =   279
         Top             =   240
         Width           =   4935
      End
   End
   Begin VB.PictureBox pctTop 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   0
      ScaleHeight     =   945
      ScaleWidth      =   22665
      TabIndex        =   0
      Top             =   0
      Width           =   22695
      Begin AIFCmp1.asxToolButton btnFlagButton 
         Height          =   345
         Index           =   0
         Left            =   130
         ToolTipText     =   "Dalok"
         Top             =   120
         Width           =   500
         _ExtentX        =   873
         _ExtentY        =   609
         BackColor       =   255
         HighlightColor  =   16777215
         HighlightDkColor=   16777215
         ShadowColor     =   16777215
         ShadowDkColor   =   16777215
         BorderStyle     =   3
         Caption         =   "D"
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
      Begin AIFCmp1.asxToolButton btnFlagButton 
         Height          =   345
         Index           =   1
         Left            =   640
         ToolTipText     =   "Szignálok"
         Top             =   120
         Width           =   500
         _ExtentX        =   873
         _ExtentY        =   609
         BackColor       =   65535
         HighlightColor  =   16777215
         HighlightDkColor=   16777215
         ShadowColor     =   16777215
         ShadowDkColor   =   16777215
         BorderStyle     =   3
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
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxToolButton btnFlagButton 
         Height          =   340
         Index           =   3
         Left            =   640
         ToolTipText     =   "Voice"
         Top             =   480
         Width           =   500
         _ExtentX        =   873
         _ExtentY        =   609
         BackColor       =   65280
         HighlightColor  =   16777215
         HighlightDkColor=   16777215
         ShadowColor     =   16777215
         ShadowDkColor   =   16777215
         BorderStyle     =   3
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
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxToolButton btnFlagButton 
         Height          =   340
         Index           =   2
         Left            =   130
         ToolTipText     =   "CLX"
         Top             =   480
         Width           =   500
         _ExtentX        =   873
         _ExtentY        =   609
         BackColor       =   16761087
         HighlightColor  =   16777215
         HighlightDkColor=   16777215
         ShadowColor     =   16777215
         ShadowDkColor   =   16777215
         BorderStyle     =   3
         Caption         =   "C"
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
      Begin MSComDlg.CommonDialog dlgMetaData 
         Left            =   2040
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin AIFCmp1.asxToolButton btnFlagButton 
         Height          =   345
         Index           =   4
         Left            =   1160
         ToolTipText     =   "Reklámok"
         Top             =   120
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   609
         BackColor       =   33023
         HighlightColor  =   16777215
         HighlightDkColor=   16777215
         ShadowColor     =   16777215
         ShadowDkColor   =   16777215
         BorderStyle     =   3
         Caption         =   "R"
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
      Begin VB.Label lblMetaData_00_Status 
         BackColor       =   &H00808080&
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
         Height          =   285
         Left            =   8760
         TabIndex        =   194
         Top             =   480
         Width           =   495
      End
      Begin VB.Label lblMetaDataHeader_Label 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   " Státusz"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   300
         Index           =   3
         Left            =   7800
         TabIndex        =   193
         Top             =   480
         Width           =   855
      End
      Begin VB.Label lblMetaDataSoundType 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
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
         Height          =   285
         Left            =   3000
         TabIndex        =   173
         Top             =   480
         Width           =   315
      End
      Begin VB.Label lblMetaDataType 
         BackColor       =   &H00808080&
         Caption         =   " voice"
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
         Height          =   285
         Left            =   6600
         TabIndex        =   139
         Top             =   480
         Width           =   975
      End
      Begin VB.Label lblMetaDataHeader_Label 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "típus"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   300
         Index           =   2
         Left            =   5280
         TabIndex        =   138
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lblMetaDataCreatedUpdated 
         BackColor       =   &H00808080&
         Caption         =   " Email"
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
         Height          =   285
         Index           =   1
         Left            =   10920
         TabIndex        =   137
         Top             =   480
         Width           =   5535
      End
      Begin VB.Label lblMetaDataHeader_Label 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Létrehozva"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   300
         Index           =   4
         Left            =   9600
         TabIndex        =   136
         Top             =   120
         Width           =   1200
      End
      Begin VB.Label lblMetaDataHeader_Label 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Módosítva"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   300
         Index           =   5
         Left            =   9600
         TabIndex        =   135
         Top             =   480
         Width           =   1200
      End
      Begin VB.Label lblMetaDataCreatedUpdated 
         BackColor       =   &H00808080&
         Caption         =   " Email"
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
         Height          =   285
         Index           =   0
         Left            =   10920
         TabIndex        =   134
         Top             =   120
         Width           =   5535
      End
      Begin VB.Label lblMetaDataID 
         BackColor       =   &H00808080&
         Caption         =   " Name"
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
         Height          =   285
         Left            =   3360
         TabIndex        =   133
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lblMetaDataHeader_Label 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Azonosító"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   300
         Index           =   1
         Left            =   1920
         TabIndex        =   132
         Top             =   480
         Width           =   975
      End
      Begin VB.Label lblMetaDataTitle 
         Caption         =   " Kampány"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3000
         TabIndex        =   131
         Top             =   120
         Width           =   6255
      End
      Begin VB.Label lblMetaDataHeader_Label 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   " Cím"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   300
         Index           =   0
         Left            =   2160
         TabIndex        =   130
         Top             =   120
         Width           =   735
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   4335
      LargeChange     =   1000
      Left            =   15960
      Max             =   2000
      SmallChange     =   10
      TabIndex        =   236
      Top             =   1080
      Width           =   255
   End
   Begin VB.PictureBox pctMenu 
      Align           =   3  'Align Left
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   10140
      Left            =   0
      ScaleHeight     =   10140
      ScaleWidth      =   1800
      TabIndex        =   43
      Top             =   975
      Width           =   1800
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   80
         TabStop         =   0   'False
         Tag             =   "00_basic"
         ToolTipText     =   "Alap adatok"
         Top             =   120
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Alap adatok"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   81
         TabStop         =   0   'False
         Tag             =   "01_contents"
         ToolTipText     =   "Tartalom"
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Tartalom"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   82
         TabStop         =   0   'False
         Tag             =   "02_msm"
         ToolTipText     =   "MSM - (Munkatársak, Szereplõk, Megszólalók)"
         Top             =   1560
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "MSM"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   3
         Left            =   120
         TabIndex        =   83
         TabStop         =   0   'False
         Tag             =   "03_production"
         ToolTipText     =   "Gyártás"
         Top             =   2040
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Gyártás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   4
         Left            =   120
         TabIndex        =   84
         TabStop         =   0   'False
         Tag             =   "04_ontheair"
         ToolTipText     =   "Sugárzások"
         Top             =   2520
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Sugárzások"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   5
         Left            =   120
         TabIndex        =   85
         TabStop         =   0   'False
         Tag             =   "05_contact"
         ToolTipText     =   "Kapcsolat"
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Kapcsolat"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   6
         Left            =   120
         TabIndex        =   86
         TabStop         =   0   'False
         Tag             =   "06_remark"
         ToolTipText     =   "Megjegyzés"
         Top             =   3480
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Megjegyzés"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   7
         Left            =   120
         TabIndex        =   87
         TabStop         =   0   'False
         Tag             =   "07_categorization"
         ToolTipText     =   "Dal adatai"
         Top             =   600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Tulajdonságok"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPanel asxButtons 
         Height          =   3525
         Left            =   0
         Top             =   6480
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   6218
         BackColor       =   14737632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin AIFCmp1.asxPowerButton btnVoiceOK 
            Height          =   375
            Left            =   120
            TabIndex        =   198
            Top             =   3000
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   49152
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "OK"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnVoiceEdit 
            Height          =   375
            Left            =   120
            TabIndex        =   199
            TabStop         =   0   'False
            Top             =   1560
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   33023
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "Szerkeszt"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnVoiceDelete 
            Height          =   375
            Left            =   120
            TabIndex        =   200
            Top             =   2520
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   255
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "Töröl"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnVoiceSave 
            Height          =   375
            Left            =   120
            TabIndex        =   201
            TabStop         =   0   'False
            Top             =   2040
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   49152
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "Ment"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnVoiceNew 
            Height          =   375
            Left            =   120
            TabIndex        =   202
            TabStop         =   0   'False
            Top             =   120
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   33023
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "Új hanganyag"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnVoiceCancel 
            Height          =   375
            Left            =   120
            TabIndex        =   203
            TabStop         =   0   'False
            Top             =   1080
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   8421504
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "Mégse"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnVoiceChange 
            Height          =   375
            Left            =   120
            TabIndex        =   276
            TabStop         =   0   'False
            Top             =   600
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            FocusStyle      =   2
            BackColor       =   33023
            HighlightDkColor=   -2147483630
            ShadowColor     =   -2147483634
            BorderStyle     =   3
            Caption         =   "Csere"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   16777215
         End
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   9
         Left            =   120
         TabIndex        =   204
         TabStop         =   0   'False
         Tag             =   "09_cuepoints"
         ToolTipText     =   "Cue pontok szerkesztése"
         Top             =   4440
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Cue pontok"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   8
         Left            =   120
         TabIndex        =   239
         TabStop         =   0   'False
         Tag             =   "08_grouping"
         ToolTipText     =   "Kategóriák létrehozása és módosítása"
         Top             =   3960
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Kategóriák"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   10
         Left            =   120
         TabIndex        =   248
         TabStop         =   0   'False
         Tag             =   "10_trashmanagement"
         ToolTipText     =   "Trash kezelés"
         Top             =   4920
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Trash kezelés"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnMenu 
         Height          =   375
         Index           =   11
         Left            =   120
         TabIndex        =   314
         TabStop         =   0   'False
         Tag             =   "10_trashmanagement"
         ToolTipText     =   "Csoportosítás"
         Top             =   5400
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   8421504
         HighlightColor  =   12632256
         HighlightDkColor=   12632256
         ShadowColor     =   12632256
         ShadowDkColor   =   12632256
         BorderStyle     =   3
         Caption         =   "Csoportosítás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   65535
         TextColor       =   16777215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   7215
      Index           =   11
      Left            =   3000
      ScaleHeight     =   7185
      ScaleWidth      =   12105
      TabIndex        =   312
      Top             =   1920
      Width           =   12135
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "11_categorization"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   11
         Left            =   4680
         TabIndex        =   313
         Top             =   0
         Visible         =   0   'False
         Width           =   1575
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   5295
      Index           =   6
      Left            =   2520
      ScaleHeight     =   5265
      ScaleWidth      =   12105
      TabIndex        =   93
      Top             =   2280
      Width           =   12135
      Begin VB.TextBox txtMetaData_06_JobNumber 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   71
         Top             =   240
         Width           =   6255
      End
      Begin AIFCmp1.asxPanel lblMetaData_06_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_06_JobNumber"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Munkaszám"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_06_Left 
         Height          =   255
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_06_AdditionalInformation_1"
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kiegészítõ "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_06_Left 
         Height          =   255
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_06_AdditionalInformation_2"
         Top             =   960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "információk"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin RichTextLib.RichTextBox rtfMetaData_06_AdditionalInformation 
         Height          =   3855
         Left            =   2280
         TabIndex        =   72
         Top             =   840
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   6800
         _Version        =   393217
         BorderStyle     =   0
         ScrollBars      =   2
         Appearance      =   0
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"frm42MetaData.frx":0ECA
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Shape shaMetaData_06_AdditionalInformation 
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         Height          =   4095
         Left            =   2160
         Top             =   720
         Width           =   6255
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "06_remark"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   4680
         TabIndex        =   100
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   5535
      Index           =   2
      Left            =   2400
      ScaleHeight     =   5505
      ScaleWidth      =   17505
      TabIndex        =   89
      Top             =   1800
      Width           =   17535
      Begin VB.TextBox txtMetaData_00_Editor 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   287
         Top             =   4200
         Width           =   6135
      End
      Begin VB.TextBox txtMetaData_00_Editor 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   286
         Top             =   3720
         Width           =   6135
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_02_OKCancel 
         Height          =   360
         Index           =   0
         Left            =   15120
         TabIndex        =   152
         ToolTipText     =   "Hozzáadás"
         Top             =   4800
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   6
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_02_OKCancel 
         Height          =   360
         Index           =   1
         Left            =   15480
         TabIndex        =   151
         ToolTipText     =   "Mégsem"
         Top             =   4800
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   255
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   0
         TextColor       =   16777215
      End
      Begin VB.TextBox txtAddNewMetaData_02 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FF00&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   146
         Top             =   4800
         Width           =   4455
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_02_Contributor 
         Height          =   360
         Left            =   8040
         TabIndex        =   142
         ToolTipText     =   "Új közremûködõ hozzáadása"
         Top             =   240
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_02_Contributor 
         Height          =   360
         Left            =   2160
         TabIndex        =   50
         Top             =   240
         Visible         =   0   'False
         Width           =   5475
         _ExtentX        =   9657
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_02_ContributorRole 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   52
         Top             =   2880
         Width           =   6255
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_02_Contributor"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Közremûködõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   255
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_02_ContributorData_01"
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Közremûködõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Right 
         Height          =   360
         Index           =   0
         Left            =   8640
         Tag             =   "lblMetaData_02_Cast"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szereposztás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   255
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_02_ContributorData_02"
         Top             =   960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "biográfiai "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   255
         Index           =   3
         Left            =   240
         Tag             =   "lblMetaData_02_ContributorData_03"
         Top             =   1200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "adatai"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   255
         Index           =   4
         Left            =   240
         Tag             =   "lblMetaData_02_ContributorRole_01"
         Top             =   2880
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Közremûködõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   255
         Index           =   5
         Left            =   240
         Tag             =   "lblMetaData_02_ContributorRole_02"
         Top             =   3120
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "szerepe"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin RichTextLib.RichTextBox rtfMetaData_02_ContributorData 
         Height          =   1695
         Left            =   2280
         TabIndex        =   51
         Top             =   840
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   2990
         _Version        =   393217
         BorderStyle     =   0
         ScrollBars      =   2
         Appearance      =   0
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"frm42MetaData.frx":0F4E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin RichTextLib.RichTextBox rtfMetaData_02_Cast 
         Height          =   3135
         Left            =   10680
         TabIndex        =   53
         Top             =   360
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   5530
         _Version        =   393217
         BorderStyle     =   0
         ScrollBars      =   2
         Appearance      =   0
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"frm42MetaData.frx":0FD2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_02_Contributor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   105
         Top             =   240
         Width           =   6255
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Editor 
         Height          =   360
         Index           =   2
         Left            =   2280
         TabIndex        =   284
         Top             =   4200
         Visible         =   0   'False
         Width           =   5835
         _ExtentX        =   10292
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Editor 
         Height          =   360
         Index           =   1
         Left            =   2280
         TabIndex        =   285
         Top             =   3720
         Visible         =   0   'False
         Width           =   5835
         _ExtentX        =   10292
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   360
         Index           =   7
         Left            =   240
         Tag             =   "lblMetaData_00_Editor1"
         Top             =   3720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerkesztõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_02_Left 
         Height          =   360
         Index           =   8
         Left            =   240
         Tag             =   "lblMetaData_00_Editor2"
         Top             =   4200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerkesztõ 2"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin VB.Shape shaMetaData_02_Cast 
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         Height          =   3375
         Left            =   10560
         Top             =   240
         Width           =   6255
      End
      Begin VB.Shape shaMetaData_02_ContributorData 
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         Height          =   1935
         Left            =   2160
         Top             =   720
         Width           =   6255
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "02_msm"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   4800
         TabIndex        =   96
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   10215
      Index           =   0
      Left            =   2160
      ScaleHeight     =   10185
      ScaleWidth      =   16545
      TabIndex        =   102
      Top             =   960
      Width           =   16575
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Language 
         Height          =   360
         Left            =   7320
         TabIndex        =   183
         ToolTipText     =   "Új nyelv hozzáadása"
         Top             =   5760
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_07_Style 
         Height          =   360
         Left            =   7320
         TabIndex        =   283
         ToolTipText     =   "Új stílus hozzáadása"
         Top             =   5280
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Performer 
         Height          =   360
         Index           =   3
         Left            =   15720
         TabIndex        =   182
         ToolTipText     =   "Új elõadó hozzáadása"
         Top             =   1200
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Performer 
         Height          =   360
         Index           =   2
         Left            =   15720
         TabIndex        =   181
         ToolTipText     =   "Új elõadó hozzáadása"
         Top             =   720
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Performer 
         Height          =   360
         Index           =   1
         Left            =   15720
         TabIndex        =   180
         ToolTipText     =   "Új elõadó hozzáadása"
         Top             =   240
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin VB.Frame fraMetaDataOptionButtons 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   3
         Left            =   2160
         TabIndex        =   293
         Top             =   7200
         Width           =   1935
         Begin VB.OptionButton optOwnProduction 
            BackColor       =   &H80000005&
            Caption         =   "Igen"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   1
            Left            =   0
            TabIndex        =   23
            Top             =   0
            Width           =   975
         End
         Begin VB.OptionButton optOwnProduction 
            BackColor       =   &H80000005&
            Caption         =   "Nem"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   0
            Left            =   960
            TabIndex        =   24
            Top             =   0
            Width           =   855
         End
      End
      Begin VB.Frame fraMetaDataOptionButtons 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   2
         Left            =   2160
         TabIndex        =   292
         Top             =   6720
         Width           =   1815
         Begin VB.OptionButton optMttv 
            BackColor       =   &H80000005&
            Caption         =   "Nem"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   0
            Left            =   960
            TabIndex        =   21
            Top             =   0
            Width           =   855
         End
         Begin VB.OptionButton optMttv 
            BackColor       =   &H80000005&
            Caption         =   "Igen"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   1
            Left            =   0
            TabIndex        =   20
            Top             =   0
            Width           =   855
         End
      End
      Begin VB.Frame fraMetaDataOptionButtons 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   1
         Left            =   2160
         TabIndex        =   291
         Top             =   6240
         Width           =   2655
         Begin VB.OptionButton optOrigin 
            BackColor       =   &H80000005&
            Caption         =   "Magyar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   1
            Left            =   0
            TabIndex        =   17
            Top             =   0
            Width           =   1335
         End
         Begin VB.OptionButton optOrigin 
            BackColor       =   &H80000005&
            Caption         =   "Külföldi"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   0
            Left            =   1320
            TabIndex        =   18
            Top             =   0
            Width           =   1335
         End
      End
      Begin VB.Frame fraMetaDataOptionButtons 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   0
         Left            =   2160
         TabIndex        =   290
         Top             =   2160
         Width           =   6135
         Begin VB.OptionButton optClassification 
            BackColor       =   &H80000005&
            Caption         =   "Eredeti"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   0
            Left            =   0
            TabIndex        =   6
            Top             =   0
            Width           =   1215
         End
         Begin VB.OptionButton optClassification 
            BackColor       =   &H80000005&
            Caption         =   "Változat"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   1
            Left            =   1440
            TabIndex        =   7
            Top             =   0
            Width           =   1455
         End
         Begin VB.OptionButton optClassification 
            BackColor       =   &H80000005&
            Caption         =   "Több mûbõl álló mix"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Index           =   2
            Left            =   3000
            TabIndex        =   8
            Top             =   0
            Width           =   2535
         End
      End
      Begin VB.Frame fraSoundFileOptions 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   1815
         Left            =   0
         TabIndex        =   261
         Top             =   7680
         Width           =   15975
         Begin VB.TextBox txtMetaData_00_Path 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Height          =   520
            Left            =   2160
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   265
            Top             =   1200
            Width           =   5175
         End
         Begin VB.TextBox txtMetaData_00_FileLength 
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
            Left            =   5280
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   264
            Top             =   240
            Width           =   3135
         End
         Begin VB.TextBox txtMetaData_00_Length 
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
            Left            =   2160
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   263
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox txtMetaData_00_Format 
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
            Left            =   2160
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   262
            Top             =   720
            Width           =   6255
         End
         Begin AIFCmp1.asxPanel lblMetaData_03_Left 
            Height          =   255
            Index           =   16
            Left            =   240
            Tag             =   "lblMetaData_03_RecordHead"
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Hanganyag"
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
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   9
            Left            =   240
            Tag             =   "lblMetaData_00_Length"
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Idõtartam"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   10
            Left            =   240
            Tag             =   "lblMetaData_00_Format"
            Top             =   720
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Formátum"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   11
            Left            =   240
            Tag             =   "lblMetaData_00_Path"
            Top             =   1200
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Elérési útja"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   12
            Left            =   3720
            Tag             =   "lblMetaData_00_FileLength"
            Top             =   240
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "File mérete"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPowerButton btnExportSound 
            Height          =   360
            Left            =   7920
            TabIndex        =   266
            ToolTipText     =   "Hanganyag exportálása"
            Top             =   1200
            Visible         =   0   'False
            Width           =   480
            _ExtentX        =   847
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   49152
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "exp"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   19
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnListenSound 
            Height          =   360
            Left            =   7440
            TabIndex        =   267
            ToolTipText     =   "Hanganyag meghallgatása"
            Top             =   1200
            Width           =   480
            _ExtentX        =   847
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "pfl"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Right 
            Height          =   360
            Index           =   15
            Left            =   8640
            Tag             =   "lblMetaData_00_FirstDay"
            ToolTipText     =   "Elsõ adásba kerülés dátuma "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Elsõ nap"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel asxMetaData_00_FirstDay 
            Height          =   360
            Left            =   10560
            Top             =   240
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   8421504
            HighlightDkColor=   8421504
            ShadowColor     =   8421504
            ShadowDkColor   =   8421504
            Caption         =   "2008.12.05 csütörtök"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
         End
         Begin MSComCtl2.DTPicker dtpMetaData_00_FirstDay 
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "yyyy ""????"" dd MM, dddd"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1038
               SubFormatType   =   0
            EndProperty
            Height          =   375
            Left            =   13200
            TabIndex        =   268
            Top             =   240
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   661
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CalendarBackColor=   4210752
            CalendarForeColor=   14737632
            CalendarTitleBackColor=   14737632
            CalendarTitleForeColor=   8388608
            Format          =   51642368
            CurrentDate     =   39068
         End
         Begin AIFCmp1.asxPanel asxMetaData_00_LastDay 
            Height          =   360
            Left            =   10560
            Top             =   720
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   8421504
            HighlightDkColor=   8421504
            ShadowColor     =   8421504
            ShadowDkColor   =   8421504
            Caption         =   "2008.12.05 csütörtök"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
         End
         Begin MSComCtl2.DTPicker dtpMetaData_00_LastDay 
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "yyyy ""????"" dd MM, dddd"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1038
               SubFormatType   =   0
            EndProperty
            Height          =   375
            Left            =   13200
            TabIndex        =   269
            Top             =   720
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   661
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CalendarBackColor=   4210752
            CalendarForeColor=   14737632
            CalendarTitleBackColor=   14737632
            CalendarTitleForeColor=   8388608
            Format          =   51642368
            CurrentDate     =   39068
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Right 
            Height          =   360
            Index           =   17
            Left            =   8640
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   1200
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Törlés dátuma "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel asxMetaData_00_DayOfDeletion 
            Height          =   360
            Left            =   10560
            Top             =   1200
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   8421504
            HighlightDkColor=   8421504
            ShadowColor     =   8421504
            ShadowDkColor   =   8421504
            Caption         =   "2008.12.05 csütörtök"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
         End
         Begin MSComCtl2.DTPicker dtpMetaData_00_DayOfDeletion 
            BeginProperty DataFormat 
               Type            =   0
               Format          =   "yyyy ""????"" dd MM, dddd"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1038
               SubFormatType   =   0
            EndProperty
            Height          =   375
            Left            =   13200
            TabIndex        =   270
            Top             =   1200
            Width           =   315
            _ExtentX        =   556
            _ExtentY        =   661
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CalendarBackColor=   4210752
            CalendarForeColor=   14737632
            CalendarTitleBackColor=   14737632
            CalendarTitleForeColor=   8388608
            Format          =   51642368
            CurrentDate     =   39068
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Right 
            Height          =   360
            Index           =   16
            Left            =   8640
            Tag             =   "lblMetaData_00_FirstDay"
            ToolTipText     =   "Elsõ adásba kerülés dátuma "
            Top             =   720
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Utolsó nap"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
      End
      Begin VB.TextBox txtMetaData_00_Genre 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   288
         Top             =   4800
         Visible         =   0   'False
         Width           =   5055
      End
      Begin VB.TextBox txtMetaData_00_TrackNr 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   4
         TabIndex        =   34
         Top             =   3600
         Width           =   975
      End
      Begin AMP3DJLib.Amp3dj Amp3dj1 
         Height          =   720
         Left            =   7680
         TabIndex        =   277
         Top             =   3720
         Width           =   720
         _Version        =   458753
         _ExtentX        =   1270
         _ExtentY        =   1270
         _StockProps     =   0
         UserData        =   0.1
      End
      Begin VB.TextBox txtMetaData_00_Month 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   14640
         MaxLength       =   2
         TabIndex        =   36
         Top             =   3600
         Width           =   495
      End
      Begin VB.TextBox txtMetaData_07_Style 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   281
         Top             =   5280
         Width           =   5055
      End
      Begin VB.TextBox txtMetaData_07_MainGroup 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   1
         Top             =   4320
         Width           =   4935
      End
      Begin VB.TextBox txtMetaData_00_OpusNr 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   5760
         MaxLength       =   60
         TabIndex        =   11
         Top             =   3120
         Width           =   2655
      End
      Begin VB.TextBox txtMetaData_00_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Index           =   3
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   5
         Top             =   1680
         Width           =   6255
      End
      Begin VB.TextBox txtMetaData_00_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   3
         Top             =   720
         Width           =   6135
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_OKCancel 
         Height          =   360
         Index           =   1
         Left            =   4920
         TabIndex        =   147
         ToolTipText     =   "Mégsem"
         Top             =   9360
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   255
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   0
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_OKCancel 
         Height          =   360
         Index           =   0
         Left            =   3600
         TabIndex        =   148
         ToolTipText     =   "Hozzáadás"
         Top             =   9240
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   6
         TextColor       =   16777215
      End
      Begin VB.TextBox txtAddNewMetaData_00 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FF00&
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
         Left            =   840
         MaxLength       =   60
         TabIndex        =   144
         Top             =   9360
         Width           =   2535
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Performer 
         Height          =   360
         Index           =   3
         Left            =   11880
         TabIndex        =   30
         Top             =   1200
         Visible         =   0   'False
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Performer 
         Height          =   360
         Index           =   2
         Left            =   11880
         TabIndex        =   28
         Top             =   720
         Visible         =   0   'False
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Performer 
         Height          =   360
         Index           =   1
         Left            =   10560
         TabIndex        =   26
         Top             =   240
         Visible         =   0   'False
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Album 
         Height          =   360
         Left            =   15720
         TabIndex        =   192
         ToolTipText     =   "Új album hozzáadása"
         Top             =   3120
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Album 
         Height          =   360
         Left            =   10560
         TabIndex        =   33
         Top             =   3120
         Visible         =   0   'False
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_00_Year 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   13560
         MaxLength       =   4
         TabIndex        =   35
         Top             =   3600
         Width           =   975
      End
      Begin VB.TextBox txtMetaData_00_ExtID 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   10
         Top             =   3120
         Width           =   1815
      End
      Begin VB.TextBox txtMetaData_00_AdditionalPerformers 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   600
         Left            =   10560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   31
         Tag             =   "txtMetaData_00_AdditionalPerformers"
         Top             =   1680
         Width           =   5055
      End
      Begin VB.TextBox txtMetaData_00_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   4
         Top             =   1200
         Width           =   6255
      End
      Begin VB.TextBox txtMetaData_00_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Index           =   4
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   9
         Top             =   2640
         Width           =   6255
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Author 
         Height          =   360
         Index           =   1
         Left            =   15840
         TabIndex        =   140
         ToolTipText     =   "Új szerzõ hozzáadása"
         Top             =   4680
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Author 
         Height          =   360
         Index           =   1
         Left            =   10560
         TabIndex        =   38
         Top             =   4680
         Visible         =   0   'False
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_00_AuthorRole 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   42
         Top             =   6840
         Width           =   5535
      End
      Begin VB.TextBox txtMetaData_00_Author 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   104
         Top             =   4680
         Width           =   5535
      End
      Begin VB.TextBox txtMetaData_00_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Index           =   0
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   2
         Top             =   240
         Width           =   6135
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_00_Title"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Cím"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   10
         Left            =   8640
         Tag             =   "lblMetaData_00_Author1"
         Top             =   4680
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerzõ 1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   10
            Left            =   1470
            TabIndex        =   259
            Tag             =   "database-author"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   13
         Left            =   8640
         Tag             =   "lblMetaData_00_Author1Role"
         Top             =   6840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerzõ szerepe"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   11
         Left            =   8640
         Tag             =   "lblMetaData_00_Author2"
         Top             =   5160
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerzõ 2"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   12
         Left            =   8640
         Tag             =   "lblMetaData_00_Author3"
         Top             =   5640
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerzõ 3"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   3
         Left            =   240
         Tag             =   "lblMetaData_00_Version"
         Top             =   2640
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Verzió"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_00_AlternativeTitle"
         Top             =   1200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Alternatív cím"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   0
         Left            =   8640
         Tag             =   "lblMetaData_00_Performer1"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elõadó 1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   1
            Left            =   1140
            TabIndex        =   255
            Tag             =   "database-performer1"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   4
            Left            =   1470
            TabIndex        =   256
            Tag             =   "performer-group1"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "cs"
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   1
         Left            =   8640
         Tag             =   "lblMetaData_00_Performer2"
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elõadó 2"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   2
            Left            =   1140
            TabIndex        =   253
            Tag             =   "database-performer2"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   5
            Left            =   1470
            TabIndex        =   254
            Tag             =   "open-performer-group2"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "cs"
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   2
         Left            =   8640
         Tag             =   "lblMetaData_00_Performer3"
         Top             =   1200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elõadó 3"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   3
            Left            =   1140
            TabIndex        =   251
            Tag             =   "database-performer3"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   6
            Left            =   1470
            TabIndex        =   252
            Tag             =   "open-performer-group3"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "cs"
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin VB.TextBox txtMetaData_00_Performer 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   174
         Top             =   240
         Width           =   5535
      End
      Begin VB.TextBox txtMetaData_00_Performer 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   11880
         MaxLength       =   60
         TabIndex        =   175
         Top             =   720
         Width           =   4215
      End
      Begin VB.TextBox txtMetaData_00_Performer 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Index           =   3
         Left            =   11880
         MaxLength       =   60
         TabIndex        =   176
         Top             =   1200
         Width           =   4335
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   255
         Index           =   4
         Left            =   8640
         Tag             =   "lblMetaData_00_AdditionalPerformers"
         Top             =   1680
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "További"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   3
         Left            =   8640
         Tag             =   "lblMetaData_00_Performer3"
         Top             =   2400
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elõadás módja"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Role 
         Height          =   360
         Left            =   10560
         TabIndex        =   32
         Top             =   2400
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   "Instrumentális"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboCollab 
         Height          =   360
         Index           =   0
         Left            =   10560
         TabIndex        =   27
         Top             =   720
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboCollab 
         Height          =   360
         Index           =   1
         Left            =   10560
         TabIndex        =   29
         Top             =   1200
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Author 
         Height          =   360
         Index           =   2
         Left            =   15840
         TabIndex        =   177
         ToolTipText     =   "Új szerzõ hozzáadása"
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Author 
         Height          =   360
         Index           =   3
         Left            =   15840
         TabIndex        =   178
         ToolTipText     =   "Új szerzõ hozzáadása"
         Top             =   5640
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_AdditionalPerformers 
         Height          =   360
         Left            =   15720
         TabIndex        =   179
         ToolTipText     =   "További elõadó hozzáadása"
         Top             =   1680
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Author 
         Height          =   360
         Index           =   2
         Left            =   10560
         TabIndex        =   39
         Top             =   5160
         Visible         =   0   'False
         Width           =   4515
         _ExtentX        =   7964
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Author 
         Height          =   360
         Index           =   3
         Left            =   10560
         TabIndex        =   40
         Top             =   5640
         Width           =   4515
         _ExtentX        =   7964
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Language 
         Height          =   360
         Left            =   2160
         TabIndex        =   16
         Top             =   5760
         Visible         =   0   'False
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   26
         Left            =   240
         Tag             =   "lblMetaData_00_Language"
         Top             =   5760
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Nyelv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   7
            Left            =   1470
            TabIndex        =   250
            Tag             =   "database-language"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   255
         Index           =   5
         Left            =   8640
         Tag             =   "lblMetaData_00_AdditionalPerformers"
         Top             =   1920
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "elõadók"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin VB.TextBox txtMetaData_00_Author 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   186
         Top             =   5160
         Width           =   5295
      End
      Begin VB.TextBox txtMetaData_00_Author 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Index           =   3
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   187
         Top             =   5640
         Width           =   5295
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   13
         Left            =   240
         Tag             =   "lblMetaData_00_Version"
         Top             =   3120
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Külsõ ID"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_00_Publisher 
         Height          =   360
         Left            =   15840
         TabIndex        =   188
         ToolTipText     =   "Új kiadó hozzáadása"
         Top             =   4200
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Publisher 
         Height          =   360
         Left            =   10560
         TabIndex        =   37
         Top             =   4200
         Visible         =   0   'False
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   9
         Left            =   8640
         Tag             =   "lblMetaData_01_Publisher"
         Top             =   4200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kiadó"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   9
            Left            =   1470
            TabIndex        =   258
            Tag             =   "database-publisher"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin VB.TextBox txtMetaData_00_Publisher 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   189
         Text            =   "4"
         Top             =   4200
         Width           =   5175
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   7
         Left            =   8640
         Tag             =   "lblMetaData_01_Publisher"
         Top             =   3120
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Album"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   8
            Left            =   1470
            TabIndex        =   257
            Tag             =   "database-album"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin VB.TextBox txtMetaData_00_Album 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   190
         Top             =   3120
         Width           =   5055
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Middle 
         Height          =   360
         Index           =   0
         Left            =   11640
         Tag             =   "lblMetaData_01_Publisher"
         Top             =   3600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kiadás év/hó."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin VB.TextBox txtMetaData_00_Language 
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   184
         Top             =   5760
         Width           =   5295
      End
      Begin AIFCmp1.asxPowerButton btnInSoundLabel 
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   249
         Top             =   0
         Visible         =   0   'False
         Width           =   285
         _ExtentX        =   503
         _ExtentY        =   450
         FocusStyle      =   2
         BorderStyle     =   3
         Caption         =   "1"
         CaptionOffsetY  =   -1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTracking     =   -1  'True
         HotTrackingColor=   16711680
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   5
         Left            =   240
         Tag             =   "lblMetaData_00_TitleTranslated"
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Fordított cím"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   6
         Left            =   240
         Tag             =   "lblMetaData_00_AlternativeTitle"
         Top             =   1680
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Tétel cím"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   21
         Left            =   240
         Tag             =   "lblMetaData_00_Classification"
         Top             =   2160
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Minõsítés"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   1
         Left            =   4080
         Tag             =   "lblMetaData_00_Version"
         Top             =   3120
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Ópusz szám"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   255
         Index           =   14
         Left            =   8640
         Tag             =   "lblMetaData_00_AdditAuthors"
         Top             =   6120
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "További"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   255
         Index           =   6
         Left            =   8640
         Tag             =   "lblMetaData_00_AdditAuthors"
         Top             =   6360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "szerzõk"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   29
         Left            =   240
         Tag             =   "lblMetaData_00_Author2"
         Top             =   6720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mttv 83. §"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   22
         Left            =   240
         Tag             =   "lblMetaData_00_Radio"
         Top             =   3840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Rádió"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_07_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   12
         Top             =   3840
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_07_MainGroup 
         Height          =   360
         Left            =   240
         Tag             =   "lblMetaData_00_MainGroup"
         Top             =   4320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kategória"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   11
            Left            =   1440
            TabIndex        =   280
            Tag             =   "database-category"
            Top             =   45
            Visible         =   0   'False
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin MSDataListLib.DataCombo cboMetaData_07_MainGroup 
         Height          =   360
         Left            =   2160
         TabIndex        =   13
         Top             =   4320
         Visible         =   0   'False
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   24
         Left            =   240
         Tag             =   "lblMetaData_00_Genre"
         Top             =   4800
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Zsáner"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Genre 
         Height          =   360
         Left            =   2160
         TabIndex        =   14
         Top             =   4800
         Visible         =   0   'False
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_07_Style 
         Height          =   360
         Left            =   2160
         TabIndex        =   15
         Top             =   5280
         Visible         =   0   'False
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   25
         Left            =   240
         Tag             =   "lblMetaData_00_Title"
         Top             =   5280
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Stílus"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
         Begin AIFCmp1.asxPowerButton btnInSoundLabel 
            Height          =   255
            Index           =   12
            Left            =   1470
            TabIndex        =   282
            Tag             =   "database-style"
            Top             =   50
            Width           =   285
            _ExtentX        =   503
            _ExtentY        =   450
            FocusStyle      =   2
            BorderStyle     =   3
            Caption         =   "..."
            CaptionOffsetY  =   -1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            HotTrackingColor=   16711680
         End
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   27
         Left            =   240
         Tag             =   "lblMetaData_00_Version"
         Top             =   6240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Származás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   28
         Left            =   4800
         Tag             =   "lblMetaData_00_Version"
         Top             =   6240
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Korhatár"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cbo_00_Ages 
         Height          =   360
         Left            =   6000
         TabIndex        =   19
         Top             =   6240
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   30
         Left            =   4080
         Tag             =   "lblMetaData_00_Author2"
         Top             =   6720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Közszolgálat"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_PublicService 
         Height          =   360
         Left            =   6000
         TabIndex        =   22
         Top             =   6720
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   32
         Left            =   4080
         Tag             =   "lblMetaData_00_Author2"
         Top             =   7200
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mûsorszám típ."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cbo_00_ProgramType 
         Height          =   360
         Left            =   6000
         TabIndex        =   25
         Top             =   7200
         Visible         =   0   'False
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   31
         Left            =   240
         Tag             =   "lblMetaData_00_Author2"
         Top             =   7200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Saját gyártás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Right 
         Height          =   360
         Index           =   8
         Left            =   8640
         Tag             =   "lblMetaData_00_Performer3"
         Top             =   3600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Track sorszám"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin VB.TextBox txtMetaData_00_AdditionalAuthors 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   600
         Left            =   10560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   41
         Tag             =   "txtMetaData_00_AdditionalPerformers"
         Top             =   6120
         Width           =   5055
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "00_basic"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   5040
         TabIndex        =   103
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   8055
      Index           =   1
      Left            =   2400
      ScaleHeight     =   8025
      ScaleWidth      =   16785
      TabIndex        =   88
      Top             =   1080
      Width           =   16815
      Begin VB.PictureBox pctPicture 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000008&
         Height          =   1800
         Index           =   1
         Left            =   4680
         ScaleHeight     =   1770
         ScaleWidth      =   1770
         TabIndex        =   244
         Top             =   5040
         Width           =   1800
         Begin VB.Label lblPicture 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "nincs kép"
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   245
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox pctPicture 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000008&
         Height          =   1800
         Index           =   0
         Left            =   2160
         ScaleHeight     =   1770
         ScaleWidth      =   1770
         TabIndex        =   242
         Top             =   5040
         Width           =   1800
         Begin VB.Label lblPicture 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "nincs kép"
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   243
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.TextBox txtMetaData_01_ShortInfo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   30
         TabIndex        =   48
         Top             =   1560
         Width           =   3375
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_01_OKCancel 
         Height          =   360
         Index           =   1
         Left            =   14040
         TabIndex        =   149
         ToolTipText     =   "Mégsem"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   255
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   0
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_01_OKCancel 
         Height          =   360
         Index           =   0
         Left            =   13680
         TabIndex        =   150
         ToolTipText     =   "Hozzáadás"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   6
         TextColor       =   16777215
      End
      Begin VB.TextBox txtAddNewMetaData_01 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FF00&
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
         Left            =   9120
         MaxLength       =   60
         TabIndex        =   145
         Top             =   5400
         Width           =   4455
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_01_Genre 
         Height          =   360
         Left            =   15360
         TabIndex        =   141
         ToolTipText     =   "Új mûfaj hozzáadása"
         Top             =   240
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_01_Genre 
         Height          =   360
         Left            =   11160
         TabIndex        =   45
         Top             =   240
         Visible         =   0   'False
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_01_KeyWords 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   10560
         MaxLength       =   60
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   47
         Top             =   720
         Width           =   6255
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Right 
         Height          =   360
         Index           =   3
         Left            =   8640
         Tag             =   "lblMetaData_01_Description"
         Top             =   2160
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Leírás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Right 
         Height          =   360
         Index           =   1
         Left            =   8640
         Tag             =   "lblMetaData_01_Genre"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mûfaj"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Right 
         Height          =   360
         Index           =   2
         Left            =   8640
         Tag             =   "lblMetaData_01_KeyWords"
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Tárgyszavak"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin RichTextLib.RichTextBox rtfMetaData_01_Description 
         Height          =   2895
         Left            =   10680
         TabIndex        =   49
         Top             =   2280
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   5106
         _Version        =   393217
         BackColor       =   8454143
         BorderStyle     =   0
         ScrollBars      =   2
         Appearance      =   0
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"frm42MetaData.frx":1056
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_01_Genre 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   10560
         MaxLength       =   60
         TabIndex        =   79
         Top             =   240
         Width           =   6255
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_08_Text"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szöveg"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin RichTextLib.RichTextBox rtfMetaData_01_Text 
         Height          =   3975
         Left            =   2280
         TabIndex        =   44
         Top             =   360
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   7011
         _Version        =   393217
         BackColor       =   16777215
         BorderStyle     =   0
         ScrollBars      =   2
         Appearance      =   0
         AutoVerbMenu    =   -1  'True
         TextRTF         =   $"frm42MetaData.frx":10DA
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Right 
         Height          =   360
         Index           =   0
         Left            =   8640
         Tag             =   "lblMetaData_01_Description"
         Top             =   1560
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Rövid infó"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPowerButton cmdPicture 
         Height          =   360
         Index           =   1
         Left            =   6600
         TabIndex        =   246
         ToolTipText     =   "Kép hozzáadása"
         Top             =   6480
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         HighlightColor  =   4210752
         HighlightDkColor=   4210752
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Caption         =   "..."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPowerButton cmdPicture 
         Height          =   360
         Index           =   0
         Left            =   4080
         TabIndex        =   247
         ToolTipText     =   "Kép hozzáadása"
         Top             =   6480
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         HighlightColor  =   4210752
         HighlightDkColor=   0
         ShadowColor     =   4210752
         ShadowDkColor   =   4210752
         BorderStyle     =   3
         Caption         =   "..."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Left 
         Height          =   360
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_08_Text"
         Top             =   4680
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Online kép"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Left 
         Height          =   255
         Index           =   2
         Left            =   2160
         Tag             =   "lblMetaData_03_RecordHead"
         Top             =   4680
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elsõ elõadó"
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
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Left 
         Height          =   255
         Index           =   3
         Left            =   4680
         Tag             =   "lblMetaData_03_RecordHead"
         Top             =   4680
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Dal/kislemez"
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
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin VB.Shape shaMetaData_01_Text 
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         Height          =   4215
         Left            =   2160
         Top             =   240
         Width           =   6375
      End
      Begin VB.Shape shaMetaData_01_Description 
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         Height          =   3135
         Left            =   10560
         Top             =   2160
         Width           =   6255
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "01_contents"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   4920
         TabIndex        =   95
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   5415
      Index           =   5
      Left            =   1800
      ScaleHeight     =   5385
      ScaleWidth      =   13185
      TabIndex        =   92
      Top             =   1200
      Width           =   13215
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_OKCancel 
         Height          =   360
         Index           =   0
         Left            =   8640
         TabIndex        =   159
         ToolTipText     =   "Hozzáadás"
         Top             =   4680
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   6
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_OKCancel 
         Height          =   360
         Index           =   1
         Left            =   9000
         TabIndex        =   158
         ToolTipText     =   "Mégsem"
         Top             =   4680
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   255
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   0
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_05_PermissionExternal 
         Height          =   360
         Left            =   2520
         TabIndex        =   70
         Top             =   2640
         Visible         =   0   'False
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_05_PermissionInternal 
         Height          =   360
         Left            =   2520
         TabIndex        =   69
         Top             =   2160
         Visible         =   0   'False
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_05_Rights 
         Height          =   360
         Left            =   2520
         TabIndex        =   68
         Top             =   1680
         Visible         =   0   'False
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_05_OriginTime 
         Height          =   360
         Left            =   2520
         TabIndex        =   67
         Top             =   1200
         Visible         =   0   'False
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_05_OriginPlace 
         Height          =   360
         Left            =   2520
         TabIndex        =   66
         Top             =   720
         Visible         =   0   'False
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtAddNewMetaData_05 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FF00&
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
         Left            =   4320
         MaxLength       =   60
         TabIndex        =   157
         Top             =   4680
         Width           =   4215
      End
      Begin AIFCmp1.asxPanel lblMetaData_05_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_05_ContactType"
         Top             =   240
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kapcsolat típusa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_05_Left 
         Height          =   360
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_05_OriginPlace"
         Top             =   720
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Származási hely"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_05_Left 
         Height          =   360
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_05_OriginTime"
         Top             =   1200
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Származási idõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_05_Left 
         Height          =   360
         Index           =   3
         Left            =   240
         Tag             =   "lblMetaData_05_Rights"
         Top             =   1680
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Jogok"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_05_Left 
         Height          =   360
         Index           =   4
         Left            =   240
         Tag             =   "lblMetaData_05_PermissionInternal"
         Top             =   2160
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Jogosultság-belsõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_05_Left 
         Height          =   360
         Index           =   5
         Left            =   240
         Tag             =   "lblMetaData_05_PermissionExternal"
         Top             =   2640
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Jogosultság-külsõ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_05_ContactType 
         Height          =   360
         Left            =   2520
         TabIndex        =   65
         Top             =   240
         Visible         =   0   'False
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_ContactType 
         Height          =   360
         Left            =   7800
         TabIndex        =   160
         ToolTipText     =   "Új kapcsolat típus hozzáadása"
         Top             =   240
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin VB.TextBox txtMetaData_05_ContactType 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   118
         Top             =   240
         Width           =   5535
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_OriginPlace 
         Height          =   360
         Left            =   7800
         TabIndex        =   161
         ToolTipText     =   "Új származási hely hozzáadása"
         Top             =   720
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_OriginTime 
         Height          =   360
         Left            =   7800
         TabIndex        =   162
         ToolTipText     =   "Új származási idõ hozzáadása"
         Top             =   1200
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_Rights 
         Height          =   360
         Left            =   7800
         TabIndex        =   163
         ToolTipText     =   "Új jog hozzáadása"
         Top             =   1680
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_PermissionInternal 
         Height          =   360
         Left            =   7800
         TabIndex        =   164
         ToolTipText     =   "Új belsõ jogosultság hozzáadása"
         Top             =   2160
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_05_PermissionExternal 
         Height          =   360
         Left            =   7800
         TabIndex        =   165
         ToolTipText     =   "Új külsõ jogosultság hozzáadása"
         Top             =   2640
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin VB.TextBox txtMetaData_05_OriginTime 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   120
         Top             =   1200
         Width           =   5535
      End
      Begin VB.TextBox txtMetaData_05_Rights 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   121
         Top             =   1680
         Width           =   5535
      End
      Begin VB.TextBox txtMetaData_05_PermissionInternal 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   122
         Top             =   2160
         Width           =   5295
      End
      Begin VB.TextBox txtMetaData_05_PermissionExternal 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   123
         Top             =   2640
         Width           =   5295
      End
      Begin VB.TextBox txtMetaData_05_OriginPlace 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   119
         Top             =   720
         Width           =   5535
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "05_contact"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   4320
         TabIndex        =   99
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   5295
      Index           =   8
      Left            =   2040
      ScaleHeight     =   5265
      ScaleWidth      =   12105
      TabIndex        =   240
      Top             =   2160
      Width           =   12135
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "08_grouping"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   4680
         TabIndex        =   241
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   5175
      Index           =   4
      Left            =   2160
      ScaleHeight     =   5145
      ScaleWidth      =   15825
      TabIndex        =   91
      Top             =   1560
      Width           =   15855
      Begin MSDataListLib.DataCombo cboMetaData_04_OnAirFurtherRadio 
         Height          =   360
         Left            =   9360
         TabIndex        =   64
         Top             =   1200
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_04_OnAirLastRadio 
         Height          =   360
         Left            =   3120
         TabIndex        =   62
         Top             =   2640
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_04_OnAirFirstRadio 
         Height          =   360
         Left            =   3120
         TabIndex        =   60
         Top             =   1200
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox txtMetaData_04_OnAirFirstTime 
         Height          =   360
         Left            =   3120
         TabIndex        =   59
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtMetaData_04_OnAirLastRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   3120
         MaxLength       =   60
         TabIndex        =   124
         Top             =   2640
         Width           =   2415
      End
      Begin VB.TextBox txtMetaData_04_OnAirFurtherRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   9360
         MaxLength       =   60
         TabIndex        =   117
         Top             =   1200
         Width           =   2415
      End
      Begin VB.TextBox txtMetaData_04_OnAirFirstRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   3120
         MaxLength       =   60
         TabIndex        =   116
         Top             =   1200
         Width           =   2415
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_04_OnAirFirstDate"
         Top             =   240
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elsõ sugárzás dátuma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_04_OnAirFirstDate 
         Height          =   360
         Left            =   3120
         Top             =   240
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Left 
         Height          =   360
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_04_OnAirFirstTime"
         Top             =   720
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elsõ sugárzás idõpontja "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Left 
         Height          =   360
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_04_OnAirFirstRadio"
         Top             =   1200
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elõször sugárzó adó"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Left 
         Height          =   360
         Index           =   3
         Left            =   240
         Tag             =   "lblMetaData_04_OnAirLastDate"
         Top             =   1680
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Utolsó sugárzás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Right 
         Height          =   360
         Index           =   0
         Left            =   6120
         Tag             =   "lblMetaData_04_OnAirFurtherDate"
         Top             =   240
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "További sugárzás dátuma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_04_OnAirLastDate 
         Height          =   360
         Left            =   3120
         Top             =   1680
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Left 
         Height          =   360
         Index           =   4
         Left            =   240
         Tag             =   "lblMetaData_04_OnAirLastTime"
         Top             =   2160
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Utolsó sugárzás idõpont."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Right 
         Height          =   360
         Index           =   1
         Left            =   6120
         Tag             =   "lblMetaData_04_OnAirFurtherTime"
         Top             =   720
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "További sugárzás idõpontja"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Right 
         Height          =   360
         Index           =   2
         Left            =   6120
         Tag             =   "lblMetaData_04_OnAirFurtherRadio"
         Top             =   1200
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "További sugárzó adó"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_04_OnAirFurtherDate 
         Height          =   360
         Left            =   9360
         Top             =   240
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel lblMetaData_04_Left 
         Height          =   360
         Index           =   5
         Left            =   240
         Tag             =   "lblMetaData_04_OnAirLastRadio"
         Top             =   2640
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Utolsó sugárzó adó"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin MSMask.MaskEdBox txtMetaData_04_OnAirLastTime 
         Height          =   360
         Left            =   3120
         TabIndex        =   61
         Top             =   2160
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtMetaData_04_OnAirFurtherTime 
         Height          =   360
         Left            =   9360
         TabIndex        =   63
         Top             =   720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSComCtl2.DTPicker dtpMetaData_04_OnAirFirstDate 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "yyyy ""????"" dd MM, dddd"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1038
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   5520
         TabIndex        =   127
         Top             =   240
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   4210752
         CalendarForeColor=   14737632
         CalendarTitleBackColor=   14737632
         CalendarTitleForeColor=   8388608
         Format          =   51642368
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_04_OnAirLastDate 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "yyyy ""????"" dd MM, dddd"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1038
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   5520
         TabIndex        =   128
         Top             =   1680
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   4210752
         CalendarForeColor=   14737632
         CalendarTitleBackColor=   14737632
         CalendarTitleForeColor=   8388608
         Format          =   51642368
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_04_OnAirFurtherDate 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "yyyy ""????"" dd MM, dddd"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1038
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   11760
         TabIndex        =   129
         Top             =   240
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   4210752
         CalendarForeColor=   14737632
         CalendarTitleBackColor=   14737632
         CalendarTitleForeColor=   8388608
         Format          =   51642368
         CurrentDate     =   39068
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "04_ontheair"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   6840
         TabIndex        =   98
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   9135
      Index           =   7
      Left            =   2400
      ScaleHeight     =   9105
      ScaleWidth      =   17385
      TabIndex        =   94
      Top             =   1080
      Width           =   17415
      Begin VB.Frame fraCategorySettings 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   7455
         Index           =   2
         Left            =   3840
         TabIndex        =   221
         Top             =   2640
         Width           =   14655
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxJinglesForCLXOriginal 
            DragIcon        =   "frm42MetaData.frx":115E
            Height          =   1545
            Left            =   9240
            TabIndex        =   317
            Top             =   1200
            Visible         =   0   'False
            Width           =   4815
            _ExtentX        =   8493
            _ExtentY        =   2725
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            BackColorSel    =   12648384
            ForeColorSel    =   8388608
            BackColorBkg    =   -2147483643
            BackColorUnpopulated=   -2147483643
            GridColorFixed  =   -2147483630
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            GridLinesFixed  =   1
            ScrollBars      =   2
            SelectionMode   =   1
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin VB.TextBox txtJingleSearch 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   9240
            MaxLength       =   60
            TabIndex        =   316
            Top             =   0
            Visible         =   0   'False
            Width           =   4815
         End
         Begin VB.Frame fraMetaDataOptionButtons 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   375
            Index           =   5
            Left            =   1920
            TabIndex        =   311
            Top             =   3120
            Width           =   1815
            Begin VB.OptionButton optOwnProductionCLX 
               BackColor       =   &H80000005&
               Caption         =   "Nem"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   400
               Index           =   0
               Left            =   960
               TabIndex        =   303
               Top             =   0
               Width           =   855
            End
            Begin VB.OptionButton optOwnProductionCLX 
               BackColor       =   &H80000005&
               Caption         =   "Igen"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   400
               Index           =   1
               Left            =   0
               TabIndex        =   302
               Top             =   0
               Width           =   855
            End
         End
         Begin VB.Frame fraMetaDataOptionButtons 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   375
            Index           =   4
            Left            =   1920
            TabIndex        =   310
            Top             =   2640
            Width           =   1815
            Begin VB.OptionButton optMttvCLX 
               BackColor       =   &H80000005&
               Caption         =   "Nem"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   400
               Index           =   0
               Left            =   960
               TabIndex        =   300
               Top             =   0
               Width           =   855
            End
            Begin VB.OptionButton optMttvCLX 
               BackColor       =   &H80000005&
               Caption         =   "Igen"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   400
               Index           =   1
               Left            =   0
               TabIndex        =   299
               Top             =   0
               Width           =   855
            End
         End
         Begin MSDataListLib.DataCombo cboMetaData_00_ProgramType_CLX 
            Height          =   360
            Left            =   5760
            TabIndex        =   304
            Top             =   3120
            Width           =   3195
            _ExtentX        =   5636
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cboMetaData_00_PublicService_CLX 
            Height          =   360
            Left            =   5760
            TabIndex        =   301
            Top             =   2640
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox txtMetaData_07_CLX_ReferenceLength 
            Height          =   360
            Left            =   1920
            TabIndex        =   295
            Top             =   480
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo cbo_00_Ages_CLX 
            Height          =   360
            Left            =   1920
            TabIndex        =   298
            Top             =   2160
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXListen 
            Height          =   360
            Index           =   4
            Left            =   8280
            TabIndex        =   275
            ToolTipText     =   "Lezáró szignál meghallgatása"
            Top             =   6120
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   49152
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "pfl"
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXListen 
            Height          =   360
            Index           =   3
            Left            =   8280
            TabIndex        =   274
            ToolTipText     =   "Elválasztó szignál meghallgatása"
            Top             =   5640
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   49152
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "pfl"
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXListen 
            Height          =   360
            Index           =   1
            Left            =   8280
            TabIndex        =   273
            ToolTipText     =   "Aláfestõ szignál meghallgatása"
            Top             =   4680
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   49152
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "pfl"
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXListen 
            Height          =   360
            Index           =   0
            Left            =   8280
            TabIndex        =   272
            ToolTipText     =   "Kezdõ szignál meghallgatása"
            Top             =   4200
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   49152
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   "pfl"
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            HotTracking     =   -1  'True
            TextColor       =   16777215
         End
         Begin MSComCtl2.UpDown updCLXUnderVol 
            Height          =   375
            Left            =   3120
            TabIndex        =   271
            Top             =   5160
            Width           =   240
            _ExtentX        =   423
            _ExtentY        =   661
            _Version        =   393216
            Max             =   0
            Min             =   -7
            Enabled         =   -1  'True
         End
         Begin VB.TextBox txtMetaData_07_CLX_Title 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   294
            Top             =   0
            Width           =   6135
         End
         Begin VB.TextBox txtMetaData_07_CLX 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Index           =   0
            Left            =   2220
            Locked          =   -1  'True
            MaxLength       =   60
            OLEDropMode     =   1  'Manual
            TabIndex        =   305
            Top             =   4200
            Width           =   6015
         End
         Begin VB.TextBox txtMetaData_07_CLX 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2220
            Locked          =   -1  'True
            MaxLength       =   60
            OLEDropMode     =   1  'Manual
            TabIndex        =   306
            Top             =   4680
            Width           =   6015
         End
         Begin VB.TextBox txtMetaData_07_CLX 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   2220
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   307
            Top             =   5160
            Width           =   855
         End
         Begin VB.TextBox txtMetaData_07_CLX 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Index           =   4
            Left            =   2220
            Locked          =   -1  'True
            MaxLength       =   60
            OLEDropMode     =   1  'Manual
            TabIndex        =   309
            Top             =   6120
            Width           =   6015
         End
         Begin VB.TextBox txtMetaData_07_CLX 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Index           =   3
            Left            =   2220
            Locked          =   -1  'True
            MaxLength       =   60
            OLEDropMode     =   1  'Manual
            TabIndex        =   308
            Top             =   5640
            Width           =   6015
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   16
            Left            =   0
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   4200
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Kezdõ szignál"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   17
            Left            =   0
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   4680
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Aláfestõ zene"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   18
            Left            =   0
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   5160
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Aláfestõ kihalkítás"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   20
            Left            =   0
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   6120
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Lezáró szignál"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXDelete 
            Height          =   360
            Index           =   0
            Left            =   8640
            TabIndex        =   222
            ToolTipText     =   "Mégsem"
            Top             =   4200
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   ""
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   17.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   0
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXDelete 
            Height          =   360
            Index           =   1
            Left            =   8640
            TabIndex        =   223
            ToolTipText     =   "Mégsem"
            Top             =   4680
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   ""
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   17.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   0
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXDelete 
            Height          =   360
            Index           =   4
            Left            =   8640
            TabIndex        =   224
            ToolTipText     =   "Mégsem"
            Top             =   6120
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   ""
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   17.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   0
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   19
            Left            =   0
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   5640
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Elválasztó szignál"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPowerButton btnMetaData_07_CLXDelete 
            Height          =   360
            Index           =   3
            Left            =   8640
            TabIndex        =   225
            ToolTipText     =   "Mégsem"
            Top             =   5640
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   255
            ShadowColor     =   16777215
            BorderStyle     =   3
            Caption         =   ""
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   17.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   0
            TextColor       =   16777215
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   4
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   1080
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Rádió"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   255
            Index           =   20
            Left            =   0
            Tag             =   "lblMetaData_03_RecordHead"
            Top             =   3840
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Beállítások"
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
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   7
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   1560
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Kategória"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   8
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   2160
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Korhatár"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_OwnerRadio_CLX 
            Height          =   360
            Left            =   1920
            TabIndex        =   296
            Top             =   1080
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_MainGroup_CLX 
            Height          =   360
            Left            =   1920
            TabIndex        =   297
            Top             =   1560
            Visible         =   0   'False
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   14
            Left            =   0
            Tag             =   "lblMetaData_00_Version"
            Top             =   2640
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Mttv 83. §"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   15
            Left            =   0
            Tag             =   "lblMetaData_00_DayOfDeletion"
            ToolTipText     =   "Utolsó adásba kerülés dátuma"
            Top             =   480
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Referenc. hossz"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin VB.TextBox txtMetaData_07_MainGroup_CLX 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   289
            Top             =   1560
            Width           =   5175
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   23
            Left            =   3840
            Tag             =   "lblMetaData_00_Title"
            Top             =   2640
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Közszolgálat"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   33
            Left            =   0
            Tag             =   "lblMetaData_00_Version"
            Top             =   3120
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Saját gyártás"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   34
            Left            =   3840
            Tag             =   "lblMetaData_00_Version"
            Top             =   3120
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Mûsorszám típ."
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_00_Left 
            Height          =   360
            Index           =   35
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "CLX címe"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxJinglesForCLX 
            DragIcon        =   "frm42MetaData.frx":1468
            Height          =   5980
            Left            =   9240
            TabIndex        =   315
            Top             =   480
            Visible         =   0   'False
            Width           =   4815
            _ExtentX        =   8493
            _ExtentY        =   10557
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            BackColorSel    =   12648384
            ForeColorSel    =   8388608
            BackColorBkg    =   -2147483643
            BackColorUnpopulated=   -2147483643
            GridColorFixed  =   -2147483630
            ScrollTrack     =   -1  'True
            FocusRect       =   0
            HighLight       =   0
            GridLinesFixed  =   1
            ScrollBars      =   2
            SelectionMode   =   1
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   12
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
      Begin VB.Frame fraCategorySettings 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   1
         Left            =   4440
         TabIndex        =   230
         Top             =   6840
         Width           =   6975
         Begin VB.TextBox txtMetaData_07_JingleEndTempo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   232
            Text            =   "0"
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtMetaData_07_JingleStartTempo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   231
            Text            =   "0"
            Top             =   0
            Width           =   375
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   18
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Kezdés"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   19
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   480
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Vége"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
      End
      Begin VB.Frame fraDayFilter 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   6735
         Left            =   7920
         TabIndex        =   215
         Top             =   720
         Width           =   4575
         Begin VB.CheckBox chkMetaData_07_SongIsActing 
            BackColor       =   &H80000005&
            Caption         =   "Automatikus szerkesztésben"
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
            Left            =   0
            TabIndex        =   219
            Top             =   0
            Width           =   3735
         End
         Begin AIFCmp1.asxPowerButton cmdSetAllToFilled 
            Height          =   360
            Left            =   3480
            TabIndex        =   217
            TabStop         =   0   'False
            Top             =   840
            Width           =   900
            _ExtentX        =   1588
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   255
            BorderStyle     =   3
            Caption         =   "mind tilt"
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
         Begin AIFCmp1.asxPowerButton cmdSetAllToEmpty 
            Height          =   360
            Left            =   3480
            TabIndex        =   218
            TabStop         =   0   'False
            Top             =   1320
            Width           =   900
            _ExtentX        =   1588
            _ExtentY        =   635
            FocusStyle      =   2
            BackColor       =   65280
            BorderStyle     =   3
            Caption         =   "mind eng."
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
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxDayFilter 
            Height          =   5415
            Left            =   0
            TabIndex        =   220
            Top             =   840
            Width           =   3405
            _ExtentX        =   6006
            _ExtentY        =   9551
            _Version        =   393216
            BackColor       =   65280
            FocusRect       =   0
            HighLight       =   0
            ScrollBars      =   0
            BorderStyle     =   0
            Appearance      =   0
            BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Begin AIFCmp1.asxPanel lblMetaData_07_Right 
            Height          =   255
            Index           =   0
            Left            =   0
            Tag             =   "lblMetaData_03_RecordHead"
            Top             =   480
            Width           =   4455
            _ExtentX        =   7858
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Napszak filter"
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
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin VB.CheckBox chkMetaData_07_JingleIsActing 
            BackColor       =   &H80000005&
            Caption         =   "Automatikus szerkesztésben"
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
            Left            =   0
            TabIndex        =   216
            Top             =   0
            Width           =   3735
         End
      End
      Begin VB.Frame fraCuePoints 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   2760
         Left            =   240
         TabIndex        =   205
         Top             =   1560
         Width           =   6345
         Begin VB.TextBox txtMetaData_07_Volume 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   3720
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   238
            Text            =   "0"
            Top             =   840
            Width           =   495
         End
         Begin VB.TextBox txtMetaData_07_TotalLength 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   3720
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   237
            Text            =   "00:00.000"
            Top             =   360
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_StartCue 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   214
            Text            =   "00:00.000"
            Top             =   360
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_Intro1 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   213
            Text            =   "00:00.000"
            Top             =   840
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_LoopStart 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   3720
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   212
            Text            =   "00:00.000"
            Top             =   1800
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_LoopEnd 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   5040
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   211
            Text            =   "00:00.000"
            Top             =   1800
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_HookStart 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   3720
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   210
            Text            =   "00:00.000"
            Top             =   2280
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_HookEnd 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   5040
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   209
            Text            =   "00:00.000"
            Top             =   2280
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_NextCue 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   208
            Text            =   "00:00.000"
            Top             =   1320
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_FadeCue 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   207
            Text            =   "00:00.000"
            Top             =   1800
            Width           =   1215
         End
         Begin VB.TextBox txtMetaData_07_EndCue 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Locked          =   -1  'True
            MaxLength       =   60
            TabIndex        =   206
            Text            =   "00:00.000"
            Top             =   2280
            Width           =   1215
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   255
            Index           =   7
            Left            =   0
            Tag             =   "lblMetaData_03_RecordHead"
            Top             =   0
            Width           =   6255
            _ExtentX        =   11033
            _ExtentY        =   450
            BorderStyle     =   1
            BackColor       =   8421504
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Cue pontok"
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
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   8
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   360
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "start"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   9
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   840
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "intro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   10
            Left            =   2520
            Tag             =   "lblMetaData_00_Title"
            Top             =   1800
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "loop"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   11
            Left            =   2520
            Tag             =   "lblMetaData_00_Title"
            Top             =   2280
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "teaser"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   12
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   1320
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "next"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   13
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   1800
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "fadeout"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   15
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   2280
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "end"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   0
            Left            =   2520
            Tag             =   "lblMetaData_00_Title"
            Top             =   360
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "total"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   17
            Left            =   2520
            Tag             =   "lblMetaData_00_Title"
            Top             =   840
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "volume"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
      End
      Begin VB.TextBox txtAddNewMetaData_07 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FF00&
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
         Left            =   2520
         MaxLength       =   60
         TabIndex        =   197
         Top             =   6600
         Width           =   3735
      End
      Begin VB.CheckBox chkMetaData_07_SongIsVisible 
         BackColor       =   &H80000005&
         Caption         =   "Adásban látható"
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
         Left            =   7920
         TabIndex        =   191
         Top             =   240
         Width           =   2295
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_07_OKCancel 
         Height          =   360
         Index           =   1
         Left            =   6600
         TabIndex        =   195
         ToolTipText     =   "Mégsem"
         Top             =   1560
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   255
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   0
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_07_OKCancel 
         Height          =   360
         Index           =   0
         Left            =   6120
         TabIndex        =   196
         ToolTipText     =   "Hozzáadás"
         Top             =   1560
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   6
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_07_Tempo 
         Height          =   360
         Left            =   7320
         TabIndex        =   233
         ToolTipText     =   "Új tempó hozzáadása"
         Top             =   1680
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin VB.Frame fraCategorySettings 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2415
         Index           =   0
         Left            =   240
         TabIndex        =   226
         Top             =   360
         Width           =   7095
         Begin VB.TextBox txtAddNewMetaData_07_Songs 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FF00&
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
            Left            =   3240
            MaxLength       =   60
            TabIndex        =   234
            Top             =   1920
            Visible         =   0   'False
            Width           =   3735
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_Tempo 
            Height          =   360
            Left            =   1920
            TabIndex        =   75
            Top             =   480
            Visible         =   0   'False
            Width           =   4395
            _ExtentX        =   7752
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.TextBox txtMetaData_07_Tempo 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   229
            Top             =   480
            Width           =   4455
         End
         Begin VB.TextBox txtMetaData_07_Bpm 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   78
            Text            =   "000"
            Top             =   1920
            Width           =   615
         End
         Begin VB.TextBox txtMetaData_07_StartTempo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   4080
            MaxLength       =   60
            TabIndex        =   228
            Text            =   "0"
            Top             =   960
            Width           =   375
         End
         Begin VB.TextBox txtMetaData_07_EndTempo 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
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
            Left            =   4080
            MaxLength       =   60
            TabIndex        =   227
            Text            =   "0"
            Top             =   1440
            Width           =   375
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   1
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Kiemelés"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   3
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   480
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Tempó"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
            Begin AIFCmp1.asxPowerButton btnInSoundLabel 
               Height          =   255
               Index           =   13
               Left            =   1470
               TabIndex        =   260
               Tag             =   "database-tempo"
               Top             =   50
               Width           =   285
               _ExtentX        =   503
               _ExtentY        =   450
               FocusStyle      =   2
               BorderStyle     =   3
               Caption         =   "..."
               CaptionOffsetY  =   -1
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   12
                  Charset         =   238
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               HotTracking     =   -1  'True
               HotTrackingColor=   16711680
            End
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   4
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   960
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Kezdés"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   5
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   1440
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Vége"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_StartingMode 
            Height          =   360
            Left            =   1920
            TabIndex        =   76
            Top             =   960
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_EndingMode 
            Height          =   360
            Left            =   1920
            TabIndex        =   77
            Top             =   1440
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   6
            Left            =   0
            Tag             =   "lblMetaData_00_Title"
            Top             =   1920
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Bpm"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin AIFCmp1.asxPanel lblMetaData_07_Left 
            Height          =   360
            Index           =   14
            Left            =   4080
            Tag             =   "lblMetaData_00_Title"
            Top             =   0
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   635
            BorderStyle     =   1
            BackColor       =   14737632
            HighlightColor  =   14737632
            HighlightDkColor=   14737632
            ShadowColor     =   14737632
            ShadowDkColor   =   14737632
            Caption         =   "Fit"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TextColor       =   0
            CaptionAlignment=   3
            CaptionOffsetX  =   4
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_Fit 
            Height          =   360
            Left            =   4920
            TabIndex        =   74
            Top             =   0
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cboMetaData_07_HighCat 
            Height          =   360
            Left            =   1920
            TabIndex        =   73
            Top             =   0
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   635
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            BackColor       =   16777215
            ForeColor       =   4210752
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "07_songs"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   5040
         TabIndex        =   101
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   8175
      Index           =   3
      Left            =   3240
      ScaleHeight     =   8145
      ScaleWidth      =   15465
      TabIndex        =   90
      Top             =   2520
      Width           =   15495
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_03_OKCancel 
         Height          =   360
         Index           =   1
         Left            =   12360
         TabIndex        =   185
         ToolTipText     =   "Mégsem"
         Top             =   6720
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   255
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   0
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_03_OKCancel 
         Height          =   360
         Index           =   0
         Left            =   12000
         TabIndex        =   154
         ToolTipText     =   "Hozzáadás"
         Top             =   6720
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   65280
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   6
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_03_Quality 
         Height          =   360
         Left            =   6360
         TabIndex        =   143
         ToolTipText     =   "Új minõség hozzáadása"
         Top             =   5880
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_03_SourceHolder 
         Height          =   360
         Left            =   6360
         TabIndex        =   156
         ToolTipText     =   "Új forráshordozó hozzáadása"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnAddNewMetaData_03_Source 
         Height          =   360
         Left            =   6360
         TabIndex        =   155
         ToolTipText     =   "Új forrás hozzáadása"
         Top             =   4920
         Visible         =   0   'False
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   635
         FocusStyle      =   2
         BackColor       =   49152
         ShadowColor     =   16777215
         BorderStyle     =   3
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   17.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         SystemGraphic   =   19
         TextColor       =   16777215
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_Quality 
         Height          =   360
         Left            =   2160
         TabIndex        =   56
         Top             =   5880
         Visible         =   0   'False
         Width           =   3555
         _ExtentX        =   6271
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_03_DataCreationMode 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   172
         Top             =   1560
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_DataCreationComputer 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   171
         Top             =   1080
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_DataModifyMode 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   170
         Top             =   3840
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_DataModifyComputer 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   169
         Top             =   3360
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_RecordModifyUser 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   168
         Top             =   4320
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_RecordModifyMode 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   167
         Top             =   3840
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_RecordModifyComputer 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   166
         Top             =   3360
         Width           =   4575
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_SourceHolder 
         Height          =   360
         Left            =   2160
         TabIndex        =   55
         Top             =   5400
         Visible         =   0   'False
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_Reviewer 
         Height          =   360
         Left            =   8880
         TabIndex        =   58
         Top             =   4920
         Visible         =   0   'False
         Width           =   5715
         _ExtentX        =   10081
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_ArchiveRecorder 
         Height          =   360
         Left            =   2160
         TabIndex        =   57
         Top             =   7080
         Visible         =   0   'False
         Width           =   3435
         _ExtentX        =   6059
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_03_DataModifyUser 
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
         Left            =   8880
         MaxLength       =   60
         TabIndex        =   115
         Top             =   4320
         Width           =   5775
      End
      Begin VB.TextBox txtMetaData_03_Reviewer 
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
         Left            =   8880
         MaxLength       =   60
         TabIndex        =   114
         Top             =   4920
         Width           =   5775
      End
      Begin VB.TextBox txtMetaData_03_DataCreationUser 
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
         Left            =   8880
         MaxLength       =   60
         TabIndex        =   113
         Top             =   2040
         Width           =   5775
      End
      Begin VB.TextBox txtMetaData_03_RecorderUser 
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   112
         Top             =   2040
         Width           =   4455
      End
      Begin VB.TextBox txtMetaData_03_ArchiveRecorder 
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   111
         Top             =   7080
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_Quality 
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   110
         Top             =   5880
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_MFNID 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   46
         Top             =   6600
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_SourceHolder 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   109
         Top             =   5400
         Width           =   4575
      End
      Begin VB.TextBox txtMetaData_03_RecordMode 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   107
         Top             =   1560
         Width           =   4455
      End
      Begin VB.TextBox txtMetaData_03_RecordComputer 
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
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   106
         Top             =   1080
         Width           =   4455
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_03_RecordDate"
         Top             =   600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Idõpont"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_RecordDate 
         Height          =   360
         Left            =   2160
         Top             =   600
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_03_RecordComputer"
         Top             =   1080
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Felvétel helye"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   3
         Left            =   240
         Tag             =   "lblMetaData_03_RecordMode"
         Top             =   1560
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Felvétel módja"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   375
         Index           =   1
         Left            =   6960
         Tag             =   "lblMetaData_03_DataCreationDate"
         Top             =   600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Idõpont"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_DataCreationDate 
         Height          =   360
         Left            =   8880
         Top             =   600
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_DataModifyDate 
         Height          =   360
         Left            =   8880
         Top             =   2880
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   255
         Index           =   11
         Left            =   6960
         Tag             =   "lblMetaData_03_ValidityDate_1"
         Top             =   5400
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Érvényesség"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   255
         Index           =   13
         Left            =   6960
         Tag             =   "lblMetaData_03_CopyrightExpirationDate_1"
         Top             =   6000
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerzõi jog"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   255
         Index           =   14
         Left            =   6960
         Tag             =   "lblMetaData_03_CopyrightExpirationDate_2"
         Top             =   6240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "lejárati dátuma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   10
         Left            =   240
         Tag             =   "lblMetaData_03_Source"
         Top             =   4920
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Forrás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   11
         Left            =   240
         Tag             =   "lblMetaData_03_SourceHolder"
         ToolTipText     =   "Forráshordozó leírása"
         Top             =   5400
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Forráshordozó"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   13
         Left            =   240
         Tag             =   "lblMetaData_03_MFNID"
         Top             =   6600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "MFN azonosító"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   12
         Left            =   240
         Tag             =   "lblMetaData_03_Quality"
         ToolTipText     =   "Minõsége: (restaurálandó, jó, rossz, stb. )"
         Top             =   5880
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Minõség"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   255
         Index           =   14
         Left            =   240
         Tag             =   "lblMetaData_03_ArchiveRecorder_1"
         ToolTipText     =   "Archív objektum rögzítõje"
         Top             =   7080
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Archív objektum"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   255
         Index           =   15
         Left            =   240
         Tag             =   "lblMetaData_03_ArchiveRecorder_2"
         ToolTipText     =   "Archív objektum rögzítõje"
         Top             =   7320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "rögzítõje"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   4
         Left            =   240
         Tag             =   "lblMetaData_03_RecorderUser"
         Top             =   2040
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Digitalizáló"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   375
         Index           =   4
         Left            =   6960
         Tag             =   "lblMetaData_03_DataCreationUser"
         ToolTipText     =   "Leíró adatok rögzítõje"
         Top             =   2040
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Adatok rögzítõje"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   10
         Left            =   6960
         Tag             =   "lblMetaData_03_Reviewer"
         Top             =   4920
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Lektoráló"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   9
         Left            =   6960
         Tag             =   "lblMetaData_03_DataModifyUser"
         Top             =   4320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Módosító"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   255
         Index           =   12
         Left            =   6960
         Tag             =   "lblMetaData_03_ValidityDate_2"
         Top             =   5640
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "dátuma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_ValidityDate 
         Height          =   360
         Left            =   8880
         Top             =   5400
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_CopyrightExpirationDate 
         Height          =   360
         Left            =   8880
         Top             =   6000
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_ValidityDate 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "yyyy ""????"" dd MM, dddd"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1038
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   11520
         TabIndex        =   125
         Top             =   5400
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   4210752
         CalendarForeColor=   14737632
         CalendarTitleBackColor=   14737632
         CalendarTitleForeColor=   8388608
         Format          =   51642368
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_CopyrightExpirationDate 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "yyyy ""????"" dd MM, dddd"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1038
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   11520
         TabIndex        =   126
         Top             =   6000
         Width           =   315
         _ExtentX        =   556
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   4210752
         CalendarForeColor=   14737632
         CalendarTitleBackColor=   14737632
         CalendarTitleForeColor=   8388608
         Format          =   51642368
         CurrentDate     =   39068
      End
      Begin VB.TextBox txtAddNewMetaData_03 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FF00&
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
         Left            =   7320
         MaxLength       =   60
         TabIndex        =   153
         Top             =   6720
         Width           =   4575
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_Source 
         Height          =   360
         Left            =   2160
         TabIndex        =   54
         Top             =   4920
         Visible         =   0   'False
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   4210752
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtMetaData_03_Source 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2160
         MaxLength       =   60
         TabIndex        =   108
         Top             =   4920
         Width           =   4575
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   6
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyDate"
         Top             =   2880
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Módosítva"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_RecordModifyDate 
         Height          =   360
         Left            =   2160
         Top             =   2880
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05 csütörtök"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   7
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyComputer"
         Top             =   3360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mód. helye"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   8
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyMode"
         Top             =   3840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mód. módja"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   9
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyUser"
         Top             =   4320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Módosító"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   8
         Left            =   6960
         Tag             =   "lblMetaData_03_DataModifyMode"
         Top             =   3840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mód. módja"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   375
         Index           =   7
         Left            =   6960
         Tag             =   "lblMetaData_03_DataModifyComputer"
         Top             =   3360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Mód. helye"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   255
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_03_RecordHead"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Felvétel"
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
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   255
         Index           =   5
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModify_Head"
         Top             =   2520
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Módosítás"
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
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   255
         Index           =   0
         Left            =   6960
         Tag             =   "lblMetaData_03_DataCreation_Head"
         Top             =   240
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Adatfelvitel"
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
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   2
         Left            =   6960
         Tag             =   "lblMetaData_03_DataCreationComputer"
         Top             =   1080
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Adatf. helye"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   3
         Left            =   6960
         Tag             =   "lblMetaData_03_DataCreationMode"
         Top             =   1560
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Adatf. módja"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   255
         Index           =   5
         Left            =   6960
         Tag             =   "lblMetaData_03_DataModify_Head"
         Top             =   2520
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Adatok módosítása"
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
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   375
         Index           =   6
         Left            =   6960
         Tag             =   "lblMetaData_03_DataModifyDate"
         Top             =   2880
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Idõpont"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
         CaptionAlignment=   3
         CaptionOffsetX  =   4
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "03_production"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   5280
         TabIndex        =   97
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctForm 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      ForeColor       =   &H80000008&
      Height          =   5295
      Index           =   9
      Left            =   1800
      ScaleHeight     =   5265
      ScaleWidth      =   17865
      TabIndex        =   235
      Top             =   5400
      Visible         =   0   'False
      Width           =   17895
   End
End
Attribute VB_Name = "frm42MetaData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WithEvents dsCmDlg As ccrpFileDialogDLL
Attribute dsCmDlg.VB_VarHelpID = -1

Private Declare Function SetParent Lib "user32" _
  (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Public frmEmbedCueEditor As Form
Public frmEmbedGrouping As Form
Public frmEmbedCategorization As Form

' database form things
Public selectedDatabaseEdit As String
Public selectedDatabaseCBO As Integer

Private extIDProblem As Boolean

Dim peekFileCreated As Boolean
Dim lngPeekFileCreatingTime As Long
Dim creatingPeak_PeakFileName As String

Dim sSourceRow_JinglesForCLX As Long

Dim sSourceDrag_JinglesForCLX As Boolean
Dim sSourceDragStarted_JinglesForCLX As Boolean

Dim fastSearchStarted_JinglesForCLX As Boolean

Dim selScroll As String

Public addSoundCallerForm As Form   ' used from Commercials

'*************************************************************************************************************
'*************************************************************************************************************
'*** creating peak files
'*************************************************************************************************************
'*************************************************************************************************************
Public Sub createPeekFile(selFile As String)
On Error GoTo ErrorHandler
    
    peekFileCreated = False
    lngPeekFileCreatingTime = GetTickCount
    
    fraMetadataProgressbar.Visible = True
    fraMetadataProgressbar.ZOrder 0
    
    Amp3dj1.closeSound 0
    If Amp3dj1.LoadSoundFast(0, selFile) = ERR_NOERROR Then
        creatingPeak_PeakFileName = Replace$(selFile, Right$(selFile, 4), ".p42")
    End If
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "createPeekFile: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Private Sub Amp3dj1_SoundLoaded(ByVal nPlayer As Integer, ByVal nItemIndex As Integer)
On Error GoTo ErrorHandler

    Amp3dj1.Waveform.AnalyzeFullSound 0, getWaveformResolutionByLength(Amp3dj1.GetSoundDuration(0))
    
    pgbMetadata.value = 0
    pgbMetadata.max = 101
    pgbMetadata.Visible = True

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3dj1_SoundLoaded: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3dj1_WaveAnalysisPerc(ByVal nPlayer As Integer, ByVal nPercentage As Integer)
On Error GoTo ErrorHandler
    
    If (nPercentage Mod 10) = 0 Then pgbMetadata.value = nPercentage
    DoEvents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3dj1_WaveAnalysisPerc: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3dj1_WaveAnalysisStart(ByVal nPlayer As Integer)
On Error GoTo ErrorHandler
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3dj1_WaveAnalysisStart: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Amp3dj1_WaveAnalysisStop(ByVal nPlayer As Integer, ByVal nTotalPeaksDetected As Long, ByVal fPeakDurationInMs As Single)
On Error GoTo ErrorHandler
    
    ' store peak file
    Amp3dj1.Waveform.PeaksSave 0, creatingPeak_PeakFileName
    Amp3dj1.closeSound 0
    
    fraMetadataProgressbar.Visible = False
    
    peekFileCreated = True
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Amp3dj1_WaveAnalysisStop: " & Err.Number & "  " & Err.Description)
End Sub
'*************************************************************************************************************
'*************************************************************************************************************
'*************************************************************************************************************
'*************************************************************************************************************


Public Sub btnMenu_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    
    If Index <> 9 Then
        setMetaDataMenuButton Index
        setMetaDataLayout_Form
        
        Select Case Index
            Case 8
                Call resizeGroupingInMetadata(frmEmbedGrouping)
                DoEvents
                frmEmbedGrouping.openMetaDataGroupByFlag
            Case 10
                Call resizeGroupingInMetadata(frmEmbedGrouping)
                DoEvents
                frmEmbedGrouping.openMetaDataTrashByFlag
                
            Case 11
                Call resizeCategorizationInMetadata(frmEmbedCategorization)
                DoEvents
                frmEmbedCategorization.openMetaDataCategorizationByFlag
                
        End Select
    Else
        ' cue editor
        Dim blnToSetVisible As Boolean
        
        If btnVoiceEdit.Enabled = True Then
            btnVoiceEdit_Click
        End If
        
        'Debug.Print "btnMenu_Click"
    
        blnToSetVisible = Not pctForm(9).Visible
        setCueEditorVisibleLayout blnToSetVisible
        
        Dim ID As Long
        Dim FileName As String
        
        If metaDataFlagIs = "D" Then
            ID = metaDataActualID_Song_DataID
            FileName = txtMetaData_00_Path.text
            
            If sFileExist(FileName) = True Then
                ' set lenght for any case! if cancel pressed in cue editor
                txtMetaData_07_TotalLength.Tag = GetSoundMSLength(FileName)
                
                setCueEditorVisibleLayout True
                Call openThisFileInCueEditor("song", ID, FileName)
            End If
        
        ElseIf metaDataFlagIs = "S" Then
            ID = metaDataActualID_Jingle
            FileName = txtMetaData_00_Path.text
            
            If sFileExist(FileName) = True Then
                ' set lenght for any case! if cancel pressed in cue editor
                txtMetaData_07_TotalLength.Tag = GetSoundMSLength(FileName)
                
                setCueEditorVisibleLayout True
                Call openThisFileInCueEditor("signal", ID, FileName)
            End If
        End If
        'txtMetaData_07_TotalLength.Tag = GetSoundMSLength(FileName)
    End If
    
    'pctMenu.SetFocus

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnMenu_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'Private Sub btnMenuCue_Click()
'On Error GoTo ErrorHandler
'
'
'
'ExitFromSub:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "btnMenu_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
'    Resume ExitFromSub
'End Sub

Public Sub btnFlagButton_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    Dim dataID As Long
    
    metaDataFlagIs = btnFlagButton(Index).Caption
    
    Select Case metaDataFlagIs
        Case "D"
            ID = metaDataActualID_Song
            dataID = metaDataActualID_Song_DataID
            metaDataTableIs = defTblSong
        Case "S"
            ID = metaDataActualID_Jingle
            metaDataTableIs = defTblJingle
        Case "C"
            ID = metaDataActualID_CLX
        Case "V"
            ID = metaDataActualID_Voice
            metaDataTableIs = defTblVoice
        Case "R"
            ID = metaDataActualID_Ads
            metaDataTableIs = defTblCommercialsSound
    End Select
    
    ' set cueeditor invisible
    setCueEditorVisibleLayout False
    
    If ID > 0 Then
        
        performMetaDataAction "open"
        
        If metaDataFlagIs <> "C" Then
            Call openThisSound(ID, dataID)
        Else
            Call openThisCLX(ID)
        End If
    Else
        performMetaDataAction "open-noid"
    End If
    
    
    If metaDataFlagIs <> "C" Then ' open first form (00_basic)
        btnMenu_Click 0
    Else
        btnMenu_Click 7 '07_song
    End If

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnFlagButton_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub














































Private Sub VScroll1_Scroll()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    
    
    For i = 0 To 7
        With pctForm(i)
            .top = pctTop.Height + (-1.4 * VScroll1.value)
        End With
    Next i

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings Player VScroll1_Scroll: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

'**********************************************************************************************
'**********************************************************************************************
'*** DIALOG
'**********************************************************************************************
'**********************************************************************************************

Public Sub DialogMetaData()
On Error GoTo ErrorHandler
    
    'MsgBox defSoundBrowserPath
    
    'On Error Resume Next
    
    Dim X As Long, Y As Long, z As Long, W As Long, h As Long, i As Long
    Dim totchar As Long     '// How many characters
    Dim FilNam As Variant        '// must be variant or object to support for...each
    
    Dim fileString As String
    
10:    If dsCmDlg Is Nothing Then
20:        Set dsCmDlg = New ccrpFileDialogDLL
30:    End If
   
       If Not frmDialogMetaData.isWindowLoaded Then
           'Debug.Print ("frmDialogMetaData isLoaded false")
           Load frmDialogMetaData
41:        DoEvents

42:        dsCmDlg.AddVBControl frmDialogMetaData.pctSoundInfo, 420, 4
43:        dsCmDlg.AddVBControl frmDialogMetaData.pctButtons, 0, 240
       Else
           'Debug.Print ("frmDialogMetaData isLoaded true")
       End If
   
    '// First, set the control's properties
44:    With dsCmDlg
45:        .ExtendedMode = 1 'chkExtendedMode.Value
46:        .FlatToolbar = 1 'chkFlatToolbar.Value
47:        '.HelpFile = "ccrpFD6.chm"
48:        .flags = .flags Or fdlgOFN_EXPLORER Or fdlgOFN_HIDEREADONLY Or fdlgOFN_ENABLESIZING
49:        '.Flags = .Flags Or fdlgOFN_EXPLORER Or fdlgOFN_ALLOWMULTISELECT Or fdlgOFN_HELPBUTTON Or fdlgOFN_HIDEREADONLY
50:        .Filter = sysCaptions_common_dialog(5) & "|*.mp3;*.mp2;*.mp1;*.ogg;*.wav;*.pcx;*.aif;*.mo3;*.it;*.xm;*.s3m;*.mtm;*.mod;*.umx;*.s48;*.s44|" & sysCaptions_common_dialog(6) & "|*.*"
51:        '.HelpCommand = fdlgHELP_INDEX
52:        '.HelpContext = 31
53:        .StartUpPosition = 2 '"centerScreen"
54:        .DialogLeft = 70
55:        .DialogTop = 40
56:        .CancelButtonCaption = sysCaptions_common_expression(43)
57:        .OkButtonCaption = "OK"
        
58:        If DirExists(defSoundBrowserPath) = True Then
59:            .InitDir = defSoundBrowserPath
60:        Else
61:            .InitDir = "C:\"
62:        End If
        
        
63:        .DialogWidth = 273
64:        .DialogHeight = 50
        
        '.View = fdlgDetails
        
65:        Select Case metaDataFlagIs
           Case "D"
67:                .DialogTitle = sysCaptions_common_dialog(7)
                
68:                With frmDialogMetaData
69:                    .lblSoundPerformer.Visible = True
70:                    .lblSoundPerformer2.Visible = True
71:                    .lblSoundPerformer3.Visible = True
72:                    .lblSoundCollab1.Visible = True
73:                    .lblSoundCollab2.Visible = True
74:                    .lblSoundVersion.Visible = True
75:                    .lblSoundAlbum.Visible = True
76:                    .lblSoundYear.Visible = True
77:                    .lblSoundGenre.Visible = True
                    
78:                    .chkFormatFileName.Visible = True
79:                    .chkDivideCollab.Visible = True
80:                    .lblFormatExtID.Visible = True
81:                    .lblFormatPerformer.Visible = True
82:                    .lblFormatTitle.Visible = True
83:                    .lblFormatVersion.Visible = True
84:                    .txtDivideExtID.Visible = True
85:                    .txtDivideTitle.Visible = True
86:                    .txtDivideVersion.Visible = True
87:                End With
            
88:            Case Else
89:                Select Case metaDataFlagIs
                    Case "S"
91:                        .DialogTitle = sysCaptions_common_dialog(8)
                   Case "V"
93:                        .DialogTitle = sysCaptions_common_dialog(9)
                   Case "R"
95:                        .DialogTitle = sysCaptions_common_dialog(9)
96:                End Select
            
97:                With frmDialogMetaData
98:                    .lblSoundPerformer.Visible = False
99:                    .lblSoundPerformer2.Visible = False
100:                    .lblSoundPerformer3.Visible = False
101:                    .lblSoundCollab1.Visible = False
102:                    .lblSoundCollab2.Visible = False
103:                    .lblSoundVersion.Visible = False
104:                    .lblSoundAlbum.Visible = False
105:                    .lblSoundYear.Visible = False
106:                    .lblSoundGenre.Visible = False
                    
107:                    .chkFormatFileName.Visible = False
108:                    .chkDivideCollab.Visible = False
109:                    .lblFormatExtID.Visible = False
110:                    .lblFormatPerformer.Visible = False
111:                    .lblFormatTitle.Visible = False
112:                    .lblFormatVersion.Visible = False
113:                    .txtDivideExtID.Visible = False
114:                    .txtDivideTitle.Visible = False
115:                    .txtDivideVersion.Visible = False
116:                End With
117:        End Select
        
118:        .ShowOpen
119: End With
    
120:    If dsCmDlg.DialogCanceled Then
121:        frmDialogMetaData.Hide
'122:        Set frmDialogMetaData = Nothing
            'Unload frmDialogMetaData
123:        Exit Sub
124:    End If
    
125:    For Each FilNam In dsCmDlg.Filenames
126:        fileString = fileString + FilNam
127:    Next
   
128:   If fileString <> "" Then
129:        frmDialogMetaData.Hide
'130:        Set frmDialogMetaData = Nothing
'131:            Unload frmDialogMetaData
132:        Exit Sub
133:    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "md DialogMetaData: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub dsCmDlg_FileBrowse(ByVal sFileName As String)
On Error GoTo ErrorHandler
    
    Dim f As String

    f = UCase(Right(sFileName, 3))
    
    With frmDialogMetaData
        .clearSoundInfos
        
        Select Case f
            Case "MP3", "MP2", "WAV", "PCX", "OGG"
                .playFile = sFileName
                .SoundInfoDialog (sFileName)
                If .isAuto = True Then Call .SoundPlay(sFileName)
            Case Else
                
        End Select
    End With
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "md dsCmDlg_FileBrowse: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub dsCmDlg_CancelDialog()
On Error GoTo ErrorHandler
   
   If (BASS_ChannelIsActive(SPflHandle)) Then Call BASS_ChannelStop(SPflHandle)
   
   performMetaDataAction "cancel"
   
'    If songAddNew = True Or songEdit = True Then
'        'songSelectedFromCue = False
'        'cmdDatabaseSongOK.Enabled = True
'    End If
'
'    If signalAddNew = True Then
'        ' go back
'        cmdDatabaseSignalNew.Enabled = True
'        cmdDatabaseSignalCancel.Enabled = False
'        cmdDatabaseSignalOK.Enabled = False
'
'        Call SignalOptionsLockedColor_Database
'        Call SignalOptionsLock_Database
'    End If

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "SSource cancelDialog: " & Err.Number & "  " & Err.Description)
End Sub

' marker
Private Sub dsCmDlg_FileSelected(ByVal sFileName As String)
On Error GoTo ErrorHandler

    Dim FileName As String
    Dim ExtrFName As String
    
    If (BASS_ChannelIsActive(SPflHandle)) Then Call BASS_ChannelStop(SPflHandle)

    defSoundBrowserPath = dsCmDlg.Path
    Call sWriteINI2("Browser", "Path", defSoundBrowserPath, INIFileNameCommon)
    
    FileName = Left$(sFileName, Len(sFileName) - 4)       ' replace .s44, .umx from the end
    
    ' new fileName
    txtMetaData_00_Path = FileName
    
    OffPFL
    
    With frmDialogMetaData
        Select Case metaDataFlagIs
            Case "D"
            If metaDataAddNew = True Then
                Call sWriteINI2("FormatTitle", "Title", defFormatFile_Title, defCommonSettingsEditor)
                Call sWriteINI2("FormatTitle", "Version", defFormatFile_Version, defCommonSettingsEditor)
                Call sWriteINI2("FormatTitle", "ExtID", defFormatFile_ExtID, defCommonSettingsEditor)
                Call sWriteINI2("FormatTitle", "UseFormating", str(defUseFormatingTitle), defCommonSettingsEditor)
                Call sWriteINI2("FormatTitle", "DivideCollab", str(defDivideCollab), defCommonSettingsEditor)
                
                
                    txtMetaData_00_Title(0).text = .lblSoundTitle.Caption
                    
                    cboMetaData_00_Performer(1).text = Trim$(.lblSoundPerformer.Caption)
                    cboMetaData_00_Performer(2).text = Trim$(.lblSoundPerformer2.Caption)
                    cboMetaData_00_Performer(3).text = Trim$(.lblSoundPerformer3.Caption)
                    
                    cboCollab(0).text = .lblSoundCollab1.Caption
                    cboCollab(1).text = .lblSoundCollab2.Caption
                    
                    cboMetaData_00_Album.text = Trim$(.browseAlbum)
                    txtMetaData_00_Year.text = Trim$(.browseYear)
                    
                    txtMetaData_00_Title(4).text = .lblSoundVersion.Caption
            End If
            
            If sFileExist(FileName) = True Then
                ' set lenght for any case! if cancel pressed in cue editor
                txtMetaData_07_TotalLength.Tag = GetSoundMSLength(FileName)
                
                setCueEditorVisibleLayout True
                Call openThisFileInCueEditor("song", 0, FileName)
            End If
            
            Case "S"
                'MsgBox "Case"
            
                If .browseTitle <> "" Then
                    txtMetaData_00_Title(0).text = .lblSoundTitle.Caption
                Else
                    txtMetaData_00_Title(0).text = ExtractF(sFileName)
                End If
                
                If sFileExist(FileName) = True Then
                    ' set lenght for any case! if cancel pressed in cue editor
                    txtMetaData_07_TotalLength.Tag = GetSoundMSLength(FileName)
                    
                    setCueEditorVisibleLayout True
                    Call openThisFileInCueEditor("signal", 0, FileName)
                End If
            
            Case "V", "R"
                Dim thisTitle As String
                
                If .browseTitle <> "" Then
                    thisTitle = .lblSoundTitle.Caption
                Else
                    thisTitle = ExtractF(sFileName)
                End If
                
                thisTitle = Replace$(thisTitle, "|", " ")
                thisTitle = Replace$(thisTitle, "@@@", " ")
                thisTitle = Replace$(thisTitle, "~", " ")
                thisTitle = Replace$(thisTitle, Chr(39), " ")
                
                txtMetaData_00_Title(0).text = thisTitle
                
                If sFileExist(FileName) = True Then
                    txtMetaData_07_TotalLength.Tag = GetSoundMSLength(FileName)
                    'setCueEditorVisibleLayout True
                    'Call openThisFileInCueEditor("signal", 0, FileName)
                End If
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SSource : dialog fileSelected" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'**************************************************************************************************************
'**************************************************************************************************************
'***
'**************************************************************************************************************
'**************************************************************************************************************
Private Sub cboMetaData_07_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboMetaData_07_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboMetaData_07_OwnerRadio))
    
    Select Case metaDataFlagIs
        Case "D"
            metaDataRadioOwnerIs(0) = ID
        Case "S"
            metaDataRadioOwnerIs(2) = ID
        Case "V"
            metaDataRadioOwnerIs(4) = ID
        Case "R"
            metaDataRadioOwnerIs(5) = ID
    End Select
    
    openMainGroupByFlag "cboMetaData_07_OwnerRadio_Click", metaDataFlagIs, 0, ID
    cboMetaData_07_MainGroup.text = ""

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboMetaData_07_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub cboMetaData_07_OwnerRadio_CLX_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboMetaData_07_OwnerRadio_CLX.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboMetaData_07_OwnerRadio_CLX))
    
    metaDataRadioOwnerIs(3) = ID
    
    openMainGroupByFlag "cboMetaData_07_OwnerRadio_CLX_Click", metaDataFlagIs, 0, ID
    cboMetaData_07_MainGroup_CLX.text = ""

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboMetaData_07_OwnerRadio_CLX_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'**************************************************************************************************************
'**************************************************************************************************************
'*** GOT FOCUS
'**************************************************************************************************************
'**************************************************************************************************************
' 00_basic
Private Sub txtMetaData_00_Title_GotFocus(Index As Integer)
    Call gotFocusText(txtMetaData_00_Title(Index))
End Sub

'Private Sub cboMetaData_00_TitleType_GotFocus()
'    Call gotFocusDataCBO(cboMetaData_00_TitleType)
'End Sub

Private Sub txtMetaData_00_ExtID_GotFocus()
    Call gotFocusText(txtMetaData_00_ExtID)  'new
End Sub

Private Sub txtMetaData_00_OpusNr_GotFocus()
    Call gotFocusText(txtMetaData_00_OpusNr)
End Sub

Private Sub txtMetaData_00_ExtID_Validate(Cancel As Boolean)
On Error GoTo ErrorHandler
    
    Dim newValue As String
    'Dim extIDArray() as string
    
    newValue = Trim$(txtMetaData_00_ExtID.text)
    newValue = LCase(newValue)
    
    extIDProblem = False
    If Len(newValue) > 0 Then Call checkExistingExtID(newValue)
      
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtMetaData_00_ExtID_Validate: " & Err.Description & "  " & Erl)
End Sub

Private Sub checkExistingExtID(selExtID As String)
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisValue As String
    
    Dim thisDataID_Song As Long
    Dim thisDataID_Jingle As Long
    
    Dim existingValueFound As Boolean
    
    Select Case metaDataFlagIs
        Case "D"
            thisDataID_Song = checkLongNumeric(lblMetaDataID.Tag)
            thisDataID_Jingle = -1
        Case "S"
            thisDataID_Song = -1
            thisDataID_Jingle = checkLongNumeric(lblMetaDataID.Tag)
    End Select
    
    
    If (Not extIDArray_Songs) = True Then
    
    Else
        For i = 0 To UBound(extIDArray_Songs)
            ' check only other songs
            If i <> thisDataID_Song Then
                thisValue = getAvailableElementString(extIDArray_Songs, i)
                thisValue = LCase(Trim$(thisValue))
                If thisValue = selExtID Then
                    existingValueFound = True
                    Exit For
                End If
            End If
        Next i
    End If
    
    If existingValueFound = False Then
        If (Not extIDArray_Jingles) = True Then
    
        Else
            For i = 0 To UBound(extIDArray_Jingles)
                ' check only other songs
                If i <> thisDataID_Jingle Then
                    thisValue = getAvailableElementString(extIDArray_Jingles, i)
                    thisValue = LCase(Trim$(thisValue))
                    If thisValue = selExtID Then
                        existingValueFound = True
                        Exit For
                    End If
                End If
            Next i
        End If
    End If
    
    If existingValueFound = True Then
        extIDProblem = True
        MsgBox "Már foglalt külsõ ID: " & selExtID, vbCritical, defApplicationName
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkExistingExtID: " & Err.Description & "  " & Erl)
End Sub


Private Sub cboMetaData_00_Genre_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_Genre)
End Sub

Private Sub cboMetaData_00_Language_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_Language)
End Sub

Private Sub cbo_00_Ages_GotFocus()
    Call gotFocusDataCBO(cbo_00_Ages)
End Sub

Private Sub cboMetaData_00_PublicService_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_PublicService)
End Sub

Private Sub cbo_00_ProgramType_GotFocus()
    Call gotFocusDataCBO(cbo_00_ProgramType)
End Sub

Private Sub cboMetaData_00_Editor_GotFocus(Index As Integer)
    Call gotFocusDataCBO(cboMetaData_00_Editor(Index))
End Sub

Private Sub cboMetaData_00_Performer_GotFocus(Index As Integer)
    Call gotFocusDataCBO(cboMetaData_00_Performer(Index))   'new
End Sub

Private Sub cboCollab_GotFocus(Index As Integer)
    Call gotFocusDataCBO(cboCollab(Index))   'new
End Sub

Private Sub cboMetaData_00_Role_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_Role)   'new
End Sub



Private Sub cboMetaData_00_Album_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_Album)   'new
End Sub

Private Sub txtMetaData_00_TrackNr_GotFocus()
    Call gotFocusText(txtMetaData_00_TrackNr)
End Sub

Private Sub txtMetaData_00_Year_GotFocus()
    Call gotFocusText(txtMetaData_00_Year)
End Sub

Private Sub txtMetaData_00_Month_GotFocus()
    Call gotFocusText(txtMetaData_00_Month)
End Sub

Private Sub cboMetaData_00_Publisher_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_Publisher)
End Sub

Private Sub cboMetaData_00_Author_GotFocus(Index As Integer)
    Call gotFocusDataCBO(cboMetaData_00_Author(Index))
End Sub

Private Sub txtMetaData_00_AuthorRole_GotFocus()
    Call gotFocusText(txtMetaData_00_AuthorRole)
End Sub

' 01_contents
Private Sub rtfMetaData_01_Text_GotFocus()
    Call gotFocusRtf(rtfMetaData_01_Text, shaMetaData_01_Text)
End Sub

Private Sub txtMetaData_01_ShortInfo_GotFocus()
    Call gotFocusText(txtMetaData_01_ShortInfo) ' new
End Sub

Private Sub rtfMetaData_01_Description_GotFocus()
    Call gotFocusRtf(rtfMetaData_01_Description, shaMetaData_01_Description)
End Sub

Private Sub cboMetaData_01_Genre_GotFocus()
    Call gotFocusDataCBO(cboMetaData_01_Genre)
End Sub
Private Sub txtMetaData_01_KeyWords_GotFocus()
    Call gotFocusText(txtMetaData_01_KeyWords)
End Sub

' 02_msm
Private Sub cboMetaData_02_Contributor_GotFocus()
    Call gotFocusDataCBO(cboMetaData_02_Contributor) ' new
End Sub
Private Sub rtfMetaData_02_ContributorData_GotFocus()
    Call gotFocusRtf(rtfMetaData_02_ContributorData, shaMetaData_02_ContributorData)
End Sub
Private Sub txtMetaData_02_ContributorRole_GotFocus()
    Call gotFocusText(txtMetaData_02_ContributorRole)
End Sub
Private Sub rtfMetaData_02_Cast_GotFocus()
    Call gotFocusRtf(rtfMetaData_02_Cast, shaMetaData_02_Cast)
End Sub

' 03_production
Private Sub cboMetaData_03_Source_GotFocus()
    Call gotFocusDataCBO(cboMetaData_03_Source)
End Sub
Private Sub cboMetaData_03_SourceHolder_GotFocus()
    Call gotFocusDataCBO(cboMetaData_03_SourceHolder)
End Sub
Private Sub txtMetaData_03_MFNID_GotFocus()
    Call gotFocusText(txtMetaData_03_MFNID)
End Sub
Private Sub cboMetaData_03_Quality_GotFocus()
    Call gotFocusDataCBO(cboMetaData_03_Quality)
End Sub
Private Sub cboMetaData_03_ArchiveRecorder_GotFocus()
    Call gotFocusDataCBO(cboMetaData_03_ArchiveRecorder)
End Sub
Private Sub cboMetaData_03_Reviewer_GotFocus()
    Call gotFocusDataCBO(cboMetaData_03_Reviewer)
End Sub

'04_ontheair
Private Sub txtMetaData_04_OnAirFirstTime_GotFocus()
    Call gotFocusTextPrompt(txtMetaData_04_OnAirFirstTime)
End Sub
Private Sub cboMetaData_04_OnAirFirstRadio_GotFocus()
    Call gotFocusDataCBO(cboMetaData_04_OnAirFirstRadio)
End Sub
Private Sub txtMetaData_04_OnAirLastTime_GotFocus()
    Call gotFocusTextPrompt(txtMetaData_04_OnAirLastTime)
End Sub
Private Sub cboMetaData_04_OnAirLastRadio_GotFocus()
    Call gotFocusDataCBO(cboMetaData_04_OnAirLastRadio)
End Sub
Private Sub txtMetaData_04_OnAirFurtherTime_GotFocus()
    Call gotFocusTextPrompt(txtMetaData_04_OnAirFurtherTime)
End Sub
Private Sub cboMetaData_04_OnAirFurtherRadio_GotFocus()
    Call gotFocusDataCBO(cboMetaData_04_OnAirFurtherRadio)
End Sub

'05_contact
Private Sub cboMetaData_05_ContactType_GotFocus()
    Call gotFocusDataCBO(cboMetaData_05_ContactType)
End Sub
Private Sub cboMetaData_05_OriginPlace_GotFocus()
    Call gotFocusDataCBO(cboMetaData_05_OriginPlace)
End Sub
Private Sub cboMetaData_05_OriginTime_GotFocus()
    Call gotFocusDataCBO(cboMetaData_05_OriginTime)
End Sub
Private Sub cboMetaData_05_Rights_GotFocus()
    Call gotFocusDataCBO(cboMetaData_05_Rights)
End Sub
Private Sub cboMetaData_05_PermissionInternal_GotFocus()
    Call gotFocusDataCBO(cboMetaData_05_PermissionInternal)
End Sub
Private Sub cboMetaData_05_PermissionExternal_GotFocus()
    Call gotFocusDataCBO(cboMetaData_05_PermissionExternal)
End Sub

'06_remark
Private Sub txtMetaData_06_JobNumber_GotFocus()
    Call gotFocusText(txtMetaData_06_JobNumber)
End Sub
Private Sub rtfMetaData_06_AdditionalInformation_GotFocus()
    Call gotFocusRtf(rtfMetaData_06_AdditionalInformation, shaMetaData_06_AdditionalInformation)
End Sub

' 07_songs
Private Sub cboMetaData_07_OwnerRadio_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_OwnerRadio)
End Sub

Private Sub cboMetaData_07_OwnerRadio_CLX_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_OwnerRadio_CLX)
End Sub
Private Sub cboMetaData_07_OwnerRadio_CLX_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_OwnerRadio_CLX)
End Sub

Private Sub cboMetaData_07_MainGroup_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_MainGroup)
End Sub

Private Sub cboMetaData_07_MainGroup_CLX_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_MainGroup_CLX)
End Sub
Private Sub cboMetaData_07_MainGroup_CLX_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_MainGroup_CLX)
End Sub


Private Sub cbo_00_Ages_CLX_GotFocus()
    Call gotFocusDataCBO(cbo_00_Ages_CLX)
End Sub
Private Sub cbo_00_Ages_CLX_lostFocus()
    Call lostFocusDataCBO(cbo_00_Ages_CLX)
End Sub

Private Sub cboMetaData_00_PublicService_CLX_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_PublicService_CLX)
End Sub
Private Sub cboMetaData_00_PublicService_CLX_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_PublicService_CLX)
End Sub


Private Sub cboMetaData_00_ProgramType_CLX_GotFocus()
    Call gotFocusDataCBO(cboMetaData_00_ProgramType_CLX)
End Sub

Private Sub cboMetaData_00_ProgramType_CLX_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_ProgramType_CLX)
End Sub

Private Sub cboMetaData_07_Fit_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_Fit)
End Sub
Private Sub cboMetaData_07_Style_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_Style)
End Sub
Private Sub cboMetaData_07_Tempo_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_Tempo)
End Sub
Private Sub cboMetaData_07_StartingMode_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_StartingMode)
End Sub
Private Sub cboMetaData_07_EndingMode_GotFocus()
    Call gotFocusDataCBO(cboMetaData_07_EndingMode)
End Sub
Private Sub txtMetaData_07_StartTempo_GotFocus()
    Call gotFocusText(txtMetaData_07_StartTempo)
End Sub
Private Sub txtMetaData_07_EndTempo_GotFocus()
Call gotFocusText(txtMetaData_07_EndTempo)
End Sub
Private Sub txtMetaData_07_Bpm_GotFocus()
Call gotFocusText(txtMetaData_07_Bpm)
End Sub
Private Sub txtMetaData_07_JingleStartTempo_GotFocus()
    Call gotFocusText(txtMetaData_07_JingleStartTempo)
End Sub
Private Sub txtMetaData_07_JingleEndTempo_GotFocus()
    Call gotFocusText(txtMetaData_07_JingleEndTempo)
End Sub

Private Sub txtMetaData_07_CLX_Title_GotFocus()
    Call gotFocusText(txtMetaData_07_CLX_Title)  'new
End Sub

Private Sub txtMetaData_07_CLX_ReferenceLength_GotFocus()
    Call gotFocusTextPrompt(txtMetaData_07_CLX_ReferenceLength)  'new
End Sub

'**************************************************************************************************************
'**************************************************************************************************************
'*** LOST FOCUS
'**************************************************************************************************************
'**************************************************************************************************************
' 00_basic
Private Sub txtMetaData_00_Title_LostFocus(Index As Integer)
    Call lostFocusText(txtMetaData_00_Title(Index))
End Sub

'Private Sub cboMetaData_00_TitleType_LostFocus()
'    Call lostFocusDataCBO(cboMetaData_00_TitleType)
'End Sub

Private Sub txtMetaData_00_ExtID_LostFocus()
    Call lostFocusText(txtMetaData_00_ExtID)  'new
End Sub

Private Sub txtMetaData_00_OpusNr_LostFocus()
    Call lostFocusText(txtMetaData_00_OpusNr)
End Sub

Private Sub cboMetaData_00_Genre_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_Genre)
End Sub

Private Sub cbo_00_Ages_LostFocus()
    Call lostFocusDataCBO(cbo_00_Ages)
End Sub

Private Sub cboMetaData_00_PublicService_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_PublicService)
End Sub

Private Sub cbo_00_ProgramType_LostFocus()
    Call lostFocusDataCBO(cbo_00_ProgramType)
End Sub


Private Sub cboMetaData_00_Editor_LostFocus(Index As Integer)
    Call lostFocusDataCBO(cboMetaData_00_Editor(Index))
End Sub

Private Sub cboMetaData_00_Performer_LostFocus(Index As Integer)
    Call lostFocusDataCBO(cboMetaData_00_Performer(Index))   'new
End Sub
Private Sub cboCollab_LostFocus(Index As Integer)
    Call lostFocusDataCBO(cboCollab(Index))   'new
End Sub
Private Sub cboMetaData_00_Role_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_Role)   'new
End Sub
Private Sub cboMetaData_00_Language_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_Language)
End Sub

Private Sub cboMetaData_00_Album_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_Album)   'new
End Sub

Private Sub txtMetaData_00_TrackNr_LostFocus()
    Call lostFocusText(txtMetaData_00_TrackNr)
End Sub

Private Sub txtMetaData_00_Year_LostFocus()
    Call lostFocusText(txtMetaData_00_Year)
End Sub

Private Sub txtMetaData_00_Month_LostFocus()
    Call lostFocusText(txtMetaData_00_Month)
End Sub



Private Sub cboMetaData_00_Publisher_LostFocus()
    Call lostFocusDataCBO(cboMetaData_00_Publisher)
End Sub

Private Sub cboMetaData_00_Author_LostFocus(Index As Integer)
    Call lostFocusDataCBO(cboMetaData_00_Author(Index))
End Sub

'Private Sub rtfMetaData_00_Author_Data_LostFocus()
'    Call lostFocusRtf(rtfMetaData_00_Author_Data, shaMetaData_00_Author_Data)
'End Sub
Private Sub txtMetaData_00_AuthorRole_LostFocus()
    Call lostFocusText(txtMetaData_00_AuthorRole)
End Sub

' 01_contents
Private Sub rtfMetaData_01_Text_LostFocus()
    Call lostFocusRtf(rtfMetaData_01_Text, shaMetaData_01_Text)
End Sub
Private Sub txtMetaData_01_ShortInfo_LostFocus()
    Call lostFocusText(txtMetaData_01_ShortInfo) ' new
End Sub

Private Sub rtfMetaData_01_Description_LostFocus()
    Call lostFocusRtf(rtfMetaData_01_Description, shaMetaData_01_Description)
End Sub
Private Sub cboMetaData_01_Genre_LostFocus()
    Call lostFocusDataCBO(cboMetaData_01_Genre)
End Sub
Private Sub txtMetaData_01_KeyWords_LostFocus()
    Call lostFocusText(txtMetaData_01_KeyWords)
End Sub

' 02_msm
Private Sub cboMetaData_02_Contributor_LostFocus()
    Call lostFocusDataCBO(cboMetaData_02_Contributor)
End Sub
Private Sub rtfMetaData_02_ContributorData_LostFocus()
    Call lostFocusRtf(rtfMetaData_02_ContributorData, shaMetaData_02_ContributorData)
End Sub
Private Sub txtMetaData_02_ContributorRole_LostFocus()
    Call lostFocusText(txtMetaData_02_ContributorRole)
End Sub
Private Sub rtfMetaData_02_Cast_LostFocus()
    Call lostFocusRtf(rtfMetaData_02_Cast, shaMetaData_02_Cast)
End Sub

' 03_production
Private Sub cboMetaData_03_Source_LostFocus()
    Call lostFocusDataCBO(cboMetaData_03_Source)
End Sub
Private Sub cboMetaData_03_SourceHolder_LostFocus()
    Call lostFocusDataCBO(cboMetaData_03_SourceHolder)
End Sub
Private Sub txtMetaData_03_MFNID_LostFocus()
    Call lostFocusText(txtMetaData_03_MFNID)
End Sub
Private Sub cboMetaData_03_Quality_LostFocus()
    Call lostFocusDataCBO(cboMetaData_03_Quality)
End Sub
Private Sub cboMetaData_03_ArchiveRecorder_LostFocus()
    Call lostFocusDataCBO(cboMetaData_03_ArchiveRecorder)
End Sub
Private Sub cboMetaData_03_Reviewer_LostFocus()
    Call lostFocusDataCBO(cboMetaData_03_Reviewer)
End Sub

'04_ontheair
Private Sub txtMetaData_04_OnAirFirstTime_LostFocus()
    Call lostFocusTextWithPrompt(txtMetaData_04_OnAirFirstTime)
End Sub
Private Sub cboMetaData_04_OnAirFirstRadio_LostFocus()
    Call lostFocusDataCBO(cboMetaData_04_OnAirFirstRadio)
End Sub
Private Sub txtMetaData_04_OnAirLastTime_LostFocus()
    Call lostFocusTextWithPrompt(txtMetaData_04_OnAirLastTime)
End Sub
Private Sub cboMetaData_04_OnAirLastRadio_LostFocus()
    Call lostFocusDataCBO(cboMetaData_04_OnAirLastRadio)
End Sub
Private Sub txtMetaData_04_OnAirFurtherTime_LostFocus()
    Call lostFocusTextWithPrompt(txtMetaData_04_OnAirFurtherTime)
End Sub
Private Sub cboMetaData_04_OnAirFurtherRadio_LostFocus()
    Call lostFocusDataCBO(cboMetaData_04_OnAirFurtherRadio)
End Sub

'05_contact
Private Sub cboMetaData_05_ContactType_LostFocus()
    Call lostFocusDataCBO(cboMetaData_05_ContactType)
End Sub
Private Sub cboMetaData_05_OriginPlace_LostFocus()
    Call lostFocusDataCBO(cboMetaData_05_OriginPlace)
End Sub
Private Sub cboMetaData_05_OriginTime_LostFocus()
    Call lostFocusDataCBO(cboMetaData_05_OriginTime)
End Sub
Private Sub cboMetaData_05_Rights_LostFocus()
    Call lostFocusDataCBO(cboMetaData_05_Rights)
End Sub
Private Sub cboMetaData_05_PermissionInternal_LostFocus()
    Call lostFocusDataCBO(cboMetaData_05_PermissionInternal)
End Sub
Private Sub cboMetaData_05_PermissionExternal_LostFocus()
    Call lostFocusDataCBO(cboMetaData_05_PermissionExternal)
End Sub

'06_remark
Private Sub txtMetaData_06_JobNumber_LostFocus()
    Call lostFocusText(txtMetaData_06_JobNumber)
End Sub
Private Sub rtfMetaData_06_AdditionalInformation_LostFocus()
    Call lostFocusRtf(rtfMetaData_06_AdditionalInformation, shaMetaData_06_AdditionalInformation)
End Sub

' 07_songs
Private Sub cboMetaData_07_OwnerRadio_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_OwnerRadio)
End Sub
Private Sub cboMetaData_07_MainGroup_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_MainGroup)
End Sub
Private Sub cboMetaData_07_Fit_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_Fit)
End Sub
Private Sub cboMetaData_07_Style_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_Style)
End Sub
Private Sub cboMetaData_07_Tempo_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_Tempo)
End Sub
Private Sub cboMetaData_07_StartingMode_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_StartingMode)
End Sub
Private Sub cboMetaData_07_EndingMode_LostFocus()
    Call lostFocusDataCBO(cboMetaData_07_EndingMode)
End Sub
Private Sub txtMetaData_07_StartTempo_LostFocus()
    Call lostFocusText(txtMetaData_07_StartTempo)
End Sub
Private Sub txtMetaData_07_EndTempo_LostFocus()
    Call lostFocusText(txtMetaData_07_EndTempo)
End Sub
Private Sub txtMetaData_07_Bpm_LostFocus()
    Call lostFocusText(txtMetaData_07_Bpm)
End Sub
Private Sub txtMetaData_07_JingleStartTempo_LostFocus()
    Call lostFocusText(txtMetaData_07_JingleStartTempo)
End Sub
Private Sub txtMetaData_07_JingleEndTempo_LostFocus()
    Call lostFocusText(txtMetaData_07_JingleEndTempo)
End Sub

Private Sub txtMetaData_07_CLX_Title_LostFocus()
    Call lostFocusText(txtMetaData_07_CLX_Title)  'new
End Sub

Private Sub txtMetaData_07_CLX_ReferenceLength_LostFocus()
    Call lostFocusTextWithPrompt(txtMetaData_07_CLX_ReferenceLength)  'new
End Sub


Private Sub dtpMetaData_00_FirstDay_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_00_FirstDay.Caption = FormatDateTime(dtpMetaData_00_FirstDay.value, vbShortDate) & " " & GetDay(dtpMetaData_00_FirstDay.value) 'Format(dtpMetaData_00_FirstDay.value, "yyyy.mm.dd") & " " & GetDay(dtpMetaData_00_FirstDay.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_00_FirstDay_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_00_LastDay_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_00_LastDay.Caption = FormatDateTime(dtpMetaData_00_LastDay.value, vbShortDate) & " " & GetDay(dtpMetaData_00_LastDay.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_00_LastDay_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_00_DayOfDeletion_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_00_DayOfDeletion.Caption = FormatDateTime(dtpMetaData_00_DayOfDeletion.value, vbShortDate) & " " & GetDay(dtpMetaData_00_DayOfDeletion.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_00_DayOfDeletion_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_ValidityDate_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_ValidityDate.Caption = FormatDateTime(dtpMetaData_03_ValidityDate.value, vbShortDate) & " " & GetDay(dtpMetaData_03_ValidityDate.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_ValidityDate_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_CopyrightExpirationDate_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_CopyrightExpirationDate.Caption = FormatDateTime(dtpMetaData_03_CopyrightExpirationDate.value, vbShortDate) & " " & GetDay(dtpMetaData_03_CopyrightExpirationDate.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_CopyrightExpirationDate_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_04_OnAirFirstDate_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_04_OnAirFirstDate.Caption = FormatDateTime(dtpMetaData_04_OnAirFirstDate.value, vbShortDate) & " " & GetDay(dtpMetaData_04_OnAirFirstDate.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_04_OnAirFirstDate_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_04_OnAirLastDate_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_04_OnAirLastDate.Caption = FormatDateTime(dtpMetaData_04_OnAirLastDate.value, vbShortDate) & " " & GetDay(dtpMetaData_04_OnAirLastDate.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_04_OnAirLastDate_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_04_OnAirFurtherDate_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_04_OnAirFurtherDate.Caption = FormatDateTime(dtpMetaData_04_OnAirFurtherDate.value, vbShortDate) & " " & GetDay(dtpMetaData_04_OnAirFurtherDate.value)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_04_OnAirFurtherDate_CloseUp: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub


Private Sub btnInSoundLabel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case btnInSoundLabel(Index).Tag
        Case "database-performer1"
            selectedDatabaseEdit = "performer"
            selectedDatabaseCBO = 1
        
        Case "database-performer2"
            selectedDatabaseEdit = "performer"
            selectedDatabaseCBO = 2
        
        Case "database-performer3"
            selectedDatabaseEdit = "performer"
            selectedDatabaseCBO = 3
        
        
        Case "performer-group1"
        selectedDatabaseEdit = "performergroup"
            selectedDatabaseCBO = 1
        
        Case "performer-group2"
            selectedDatabaseEdit = "performergroup"
            selectedDatabaseCBO = 2
        
        Case "performer-group3"
            selectedDatabaseEdit = "performergroup"
            selectedDatabaseCBO = 3
        
        
        Case "database-language"
            selectedDatabaseEdit = "language"
            selectedDatabaseCBO = 1
            
        Case "database-album"
            selectedDatabaseEdit = "media"
            selectedDatabaseCBO = 1
            
        
        Case "database-publisher"
            selectedDatabaseEdit = "publisher"
            selectedDatabaseCBO = 1
            
        Case "database-author"
            selectedDatabaseEdit = "author"
            selectedDatabaseCBO = 1
            
        
        Case "database-category"
            selectedDatabaseEdit = "category"
            selectedDatabaseCBO = 1
            
        Case "database-style"
            selectedDatabaseEdit = "style"
            selectedDatabaseCBO = 1
            
        Case "database-tempo"
            selectedDatabaseEdit = "tempo"
            selectedDatabaseCBO = 1
        Case Else
        
    End Select
        
    frm42SongDatabase.Show
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnInSoundLabel_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub updCLXUnderVol_Change()
On Error GoTo ErrorHandler

    txtMetaData_07_CLX(2).text = updCLXUnderVol.value & " dB"

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "updCLXUnderVol_Change: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

'Private Sub btnMetaData_07_CLXEdit_Click(Index As Integer)
'On Error GoTo ErrorHandler
'
'
'
'ErrorExiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "btnMetaData_07_CLXEdit_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
'    Resume ErrorExiting
'End Sub

Private Sub btnMetaData_07_CLXListen_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    ''Static prevIndex As Integer
    
    Dim soundID As Long
    
    If pflOn = True Then
        Call OffPFL
    Else
        soundID = checkLongNumeric(txtMetaData_07_CLX(Index).Tag)
        If soundID = 0 Then Exit Sub
        
        'Debug.Print "" & Index & " " & soundID
        
        Call playSinglePFL("metadata", "S", 0, _
                            GetTotalPath("S", soundID), _
                            txtMetaData_07_CLX(Index).text, _
                            0, _
                            0, _
                            0, _
                            updCLXUnderVol.value)
    End If

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnMetaData_07_CLXListen_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnMetaData_07_CLXDelete_Click(Index As Integer)
On Error GoTo ErrorHandler

    Dim ans As Integer
    Dim selID As Long
    Dim selectedComponent As String
    Dim selectedTitle As String
    
    selID = checkLongNumeric(txtMetaData_07_CLX(Index).Tag)
    
    If selID = 0 Then Exit Sub
    
    Select Case Index
        Case 0
            selectedTitle = txtMetaData_07_CLX(0).text
            selectedComponent = "a kezdõ szignált"
        Case 1
            selectedTitle = txtMetaData_07_CLX(1).text
            selectedComponent = "az aláfestõ zenét"
        Case 3
            selectedTitle = txtMetaData_07_CLX(3).text
            selectedComponent = "az elválasztó szignált"
        Case 4
            selectedTitle = txtMetaData_07_CLX(4).text
            selectedComponent = "a lezáró szignált"
    End Select
    
    ans = MsgBox("Biztos törli " & selectedComponent & "?", vbOKCancel + vbQuestion, defApplicationName)
    
    If ans = vbOK Then
        Select Case Index
            Case 0
                txtMetaData_07_CLX(0).Tag = 0
                txtMetaData_07_CLX(0).text = ""
                btnMetaData_07_CLXListen(0).Enabled = False
                btnMetaData_07_CLXDelete(0).Enabled = False
            Case 1
                txtMetaData_07_CLX(1).Tag = 0
                txtMetaData_07_CLX(1).text = ""
                btnMetaData_07_CLXListen(1).Enabled = False
                btnMetaData_07_CLXDelete(1).Enabled = False
            Case 3
                txtMetaData_07_CLX(3).Tag = 0
                txtMetaData_07_CLX(3).text = ""
                btnMetaData_07_CLXListen(3).Enabled = False
                btnMetaData_07_CLXDelete(3).Enabled = False
            Case 4
                txtMetaData_07_CLX(4).Tag = 0
                txtMetaData_07_CLX(4).text = ""
                btnMetaData_07_CLXListen(4).Enabled = False
                btnMetaData_07_CLXDelete(4).Enabled = False
        End Select
    End If
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnMetaData_07_CLXDelete_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub flxJinglesForCLX_Click()
On Error GoTo ErrorHandler
    
    Dim lCol As Integer
    Static m_SortColumn As Integer
    
    With flxJinglesForCLX
        If .Rows = 1 Then Exit Sub
            
       ' selScroll = "jinglesForCLX"

        If .MouseRow = 0 Then
            m_SortColumn = .MouseCol
            .Row = 1
            .RowSel = .Rows - 1
            .Col = m_SortColumn
            
            .Sort = flexSortStringAscending

            .Row = 0
            For lCol = 0 To .Cols - 1
                .Col = lCol
                If lCol = m_SortColumn Then
                    .CellForeColor = vbRed
                Else: .CellForeColor = vbWhite
                End If
            Next lCol

            'txtJingleSearchInLine.SetFocus
        End If
    End With
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesForCLX_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub flxJinglesForCLX_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim thisRow As Long
    Dim soundID As Long
    
    With flxJinglesForCLX
        thisRow = .RowSel
        sSourceRow_JinglesForCLX = thisRow
        fastSearchStarted_JinglesForCLX = False
        
        If .MouseRow = 0 Then Exit Sub
        soundID = checkLongNumeric(.TextMatrix(thisRow, 3))
     
        .Redraw = False
        
        If Button = 1 Then
            highlightThisRowJinglesForCLX flxJinglesForCLX, thisRow, 1, 0, 4
            
            txtJingleSearch.text = .TextMatrix(thisRow, 0)
            'txtJingleSearchInLine.backColor = &H8000000F
              
            If (BASS_ChannelIsActive(SPflHandle)) Then
                Call BASS_ChannelStop(SPflHandle)
                Call OffPFL
            Else
                'senderMove = True
            End If
            
            If btnVoiceSave.Enabled = True Then
                sSourceDrag_JinglesForCLX = True
            Else
                sSourceDrag_JinglesForCLX = False
            End If
            
        End If
        
        If thisRow > 0 And Button = 2 Then
            Call playSinglePFL("jinglesforclx", "S", soundID, GetTotalPath("S", soundID), .TextMatrix(thisRow, 0), _
                0, 0, 0, 0)
'            Call playPFL("source", "S", soundID, GetTotalPath("S", soundID), _
'                    .TextMatrix(thisRow, 0), _
'                    0, _
'                    0, nextStart / 1000)
            
        End If
        .Redraw = True
    End With
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesForCLX_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub flxJinglesForCLX_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If selScroll <> "clxjingles" Then selScroll = "clxjingles"
    
    If sSourceDrag_JinglesForCLX = True Then
        If sSourceDragStarted_JinglesForCLX = False Then
            With flxJinglesForCLX
                If .MouseRow <> sSourceRow_JinglesForCLX Then
                    sSourceDragStarted_JinglesForCLX = True
                    .ScrollBars = flexScrollBarNone
                    .Drag vbBeginDrag
                End If
            End With
        End If
    End If

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesForCLX_MouseMove: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub flxJinglesForCLX_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    resetSSourceJinglesForCLX
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesForCLX_MouseUp: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Private Sub flxJinglesForCLX_DragDrop(Source As Control, X As Single, Y As Single)
On Error GoTo ErrorHandler

    resetSSourceJinglesForCLX
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxNewsList_DragDrop: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Private Sub resetSSourceJinglesForCLX()
On Error Resume Next
    
    sSourceDrag_JinglesForCLX = False
    sSourceDragStarted_JinglesForCLX = False
    If flxJinglesForCLX.ScrollBars <> flexScrollBarVertical Then flxJinglesForCLX.ScrollBars = flexScrollBarVertical
    
End Sub

Private Sub highlightThisRowJinglesForCLX(grid As MSHFlexGrid, selRow As Long, startRow As Long, startCol As Integer, endCol As Integer)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim lCol As Integer
    
    With grid
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .Row = lRow
            
            For lCol = startCol To endCol
                .Col = lCol
                .CellBackColor = .backColor
                .CellForeColor = .ForeColor
            Next lCol
        Next lRow
        
        If selRow <> -1 Then
            ' color opened
            .Row = selRow
            
            For lCol = startCol To endCol
                .Col = lCol
                .CellBackColor = &H80FFFF
                .CellForeColor = vbBlack
            Next lCol
        End If
        
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "highlightThisRowJinglesForCLX: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Private Sub txtJingleSearch_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, False) = False Then
        txtJingleSearch.text = ""
        'askQuestion sysCaptions_common_warning(42), ""
        Exit Sub
    End If
    
    txtJingleSearch.text = ""
    txtJingleSearch.backColor = vbWhite
    fastSearchStarted_JinglesForCLX = True
   
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtRecordSearch_Click: " & Err.Number & "  " & Erl)
    Resume ErrorExiting
End Sub

Private Sub txtJingleSearch_GotFocus()
On Error GoTo ErrorHandler

    'disableButtonAction = True
    
    'fastSearchTime = 0

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtJingleSearch_GotFocus: " & Err.Number)
End Sub

Private Sub txtJingleSearch_LostFocus()
On Error GoTo ErrorHandler

    'disableButtonAction = False
    'txtJingleSearch.backColor = &HC0C0C0
    fastSearchStarted_JinglesForCLX = False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtJingleSearch_LostFocus: " & Err.Number)
End Sub

Private Sub txtJingleSearch_Change()
On Error GoTo ErrorHandler
    
    Dim searchString As String
    
    If fastSearchStarted_JinglesForCLX = False Then Exit Sub
    
    searchString = UCase(Trim$(txtJingleSearch.text))
    If Len(searchString) < 2 Then
        fillJinglesForCLX
        Exit Sub
    Else
        flxJinglesForCLX.Rows = 2
        flxJinglesForCLX.TextMatrix(1, 0) = ""
        flxJinglesForCLX.TextMatrix(1, 1) = ""
    End If
    
    SearchJingleForCLX_FastMode searchString
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtJingleSearch: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub SearchJingleForCLX_FastMode(searchString As String)
10    On Error GoTo ErrorHandler

          Dim lRow As Long
          Dim selText As String
          Dim selBackColor As Long
          Dim selForeColor As Long
          Dim foundCount As Integer
          
          Dim where As Long
          
20        With flxJinglesForCLXOriginal
              flxJinglesForCLX.Redraw = False
30            .Redraw = False
40            For lRow = 1 To .Rows - 1
                  ' reset match
50                .TextMatrix(lRow, 5) = "X"
60            Next lRow
              
70            For lRow = 1 To .Rows - 1
                  ' performer
80                selText = UCase(.TextMatrix(lRow, 0))
90                If Len(selText) > 0 Then
100                   If InStr(selText, searchString) > 0 Then
110                       where = flxJinglesForCLX.Rows
120                       flxJinglesForCLX.AddItem "", where
130                       flxJinglesForCLX.Row = where
140                       flxJinglesForCLX.TextMatrix(where, 0) = Replace(.TextMatrix(lRow, 0), "chr(39)", "'")
150                       flxJinglesForCLX.Col = 0
160                       flxJinglesForCLX.CellAlignment = flexAlignLeftCenter
                          
170                       flxJinglesForCLX.TextMatrix(where, 1) = GetShortTime(checkLongNumeric(.TextMatrix(lRow, 2)) / 1000)
180                       flxJinglesForCLX.Col = 1
190                       flxJinglesForCLX.CellAlignment = flexAlignLeftCenter
                          
200                       flxJinglesForCLX.TextMatrix(where, 2) = .TextMatrix(lRow, 2)
210                       flxJinglesForCLX.TextMatrix(where, 3) = .TextMatrix(lRow, 3)
220                       flxJinglesForCLX.TextMatrix(where, 4) = .TextMatrix(lRow, 4)
230                       flxJinglesForCLX.TextMatrix(where, 5) = .TextMatrix(lRow, 5)
                          
                          'selBackColor = vbGreen
                          'selForeColor = vbBlack
240                       foundCount = foundCount + 1
250                       .TextMatrix(lRow, 5) = foundCount
                      'Else
                          'selBackColor = vbGreen
                          'selForeColor = vbBlack
260                   End If
                      '.col = 1
                      '.row = lRow
                      '.CellBackColor = selBackColor
                      '.CellForeColor = selForeColor
270               End If
280           Next lRow
              
              ' sort only if no separate search window
290           .Row = 1
300           .RowSel = .Rows - 1
310           .Col = 5
320           .Sort = flexSortStringAscending
330           .TopRow = 1
340           .Redraw = True
350        End With
           
360        If flxJinglesForCLX.Rows > 2 Then flxJinglesForCLX.RemoveItem 1
           flxJinglesForCLX.Redraw = True
       
370   Exit Sub
ErrorHandler:
380       Call ErrorLogWrite("ERR", "SearchJingleForCLX_FastMode: " & Err.Description & " " & Erl)
390       flxJinglesForCLX.Redraw = True
        flxJinglesForCLXOriginal.Redraw = True
End Sub


Private Sub txtMetaData_07_CLX_DragDrop(Index As Integer, Source As Control, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    Dim title As String
    
    resetSSourceJinglesForCLX
    
    If Source.name = "flxJinglesForCLX" Then
        With flxJinglesForCLX
            ID = checkLongNumeric(.TextMatrix(sSourceRow_JinglesForCLX, 3))
            title = .TextMatrix(sSourceRow_JinglesForCLX, 0)
            
            txtMetaData_07_CLX(Index).Tag = ID
            txtMetaData_07_CLX(Index).text = title
            
            btnMetaData_07_CLXListen(Index).Enabled = True
            btnMetaData_07_CLXDelete(Index).Enabled = True
        End With
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtMetaData_07_CLX_DragDrop" & Err.Description)
End Sub


Private Sub txtMetaData_07_CLX_OLEDragDrop(Index As Integer, data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim commandText As String
    
    If btnMetaData_07_CLXDelete(Index).Enabled = False Then Exit Sub
    
    resetSSourceJinglesForCLX
    
    If data.GetFormat(vbCFText) Then
        commandText = data.GetData(vbCFText)
        If Left$(commandText, 16) <> "TRANSFER_browser" Then Exit Sub
         
        Call extractDragCommandOwnMetaData("clx", Index, commandText)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtMetaData_07_CLX_OLEDragDrop" & Err.Number)
End Sub

Private Sub extractDragCommandOwnMetaData(whereDragTo As String, Index As Integer, ByVal dragCommand As String)
10    On Error GoTo ErrorHandler
          
          Dim flag As String
          Dim title As String
          Dim dispLength As Double
          Dim dispPlayLength As Double
          Dim dispIntro As Double
          Dim startCue As Long
          Dim intro1 As Long
          Dim intro2 As Long
          Dim intro3 As Long
          Dim nextCue As Long
          Dim fadeCue As Long
          Dim endCue As Long
          Dim ID As Long
          
          Dim soundPath As String
          Dim totalPath As String
          Dim category As String
          Dim highCat As Integer
          Dim volume As Integer
          Dim performer1ID As Long
          Dim performer2ID As Long
          Dim performer3ID As Long        ' added 20110130
          Dim msTotalLength As Long
          Dim msLength As Long
          Dim msPlayLength As Long
          Dim loopStart As Long
          Dim loopEnd As Long
          Dim teaserStart As Long
          Dim teaserEnd As Long
          Dim songVersion As String
          Dim shortNotice As String
          
          Dim powerIntroID As Long    ' added 20110130
          Dim powerIntroPos As Long   ' added 20110130
          Dim powerIntroDuck As Integer   ' added 20110130
          Dim powerIntroTitle As String   ' added 20110130
          Dim songCollab As String ' added 20110130

          Dim dataInfo As String
          
          Dim dragCommandArray() As String
          
          ' specific data:
          
          ' move in surfer between groups
          ' voice group
          Dim voiceGroup As Long
          
          
20        dragCommandArray = Split(dragCommand, ";")
          
30        flag = dragCommandArray(4)
40        title = dragCommandArray(5)
50        dispIntro = CDbl(dragCommandArray(6))
60        dispLength = CDbl(dragCommandArray(7))
70        dispPlayLength = CDbl(dragCommandArray(8))
80        ID = checkLongNumeric(dragCommandArray(9))
          
90        dataInfo = dragCommandArray(10)
100       soundPath = dragCommandArray(13)
110       volume = checkNumeric(dragCommandArray(14))
120       category = checkLongNumeric(dragCommandArray(15))
130       performer1ID = checkLongNumeric(dragCommandArray(16))
140       msLength = checkLongNumeric(dragCommandArray(17))
150       msPlayLength = checkLongNumeric(dragCommandArray(18))
          
160       startCue = checkLongNumeric(dragCommandArray(19))
170       intro1 = checkLongNumeric(dragCommandArray(20))
180       intro2 = checkLongNumeric(dragCommandArray(21))
190       nextCue = checkLongNumeric(dragCommandArray(22))
200       fadeCue = checkLongNumeric(dragCommandArray(23))
210       loopStart = checkLongNumeric(dragCommandArray(24))
220       loopEnd = checkLongNumeric(dragCommandArray(25))
230       teaserStart = checkLongNumeric(dragCommandArray(26))
240       teaserEnd = checkLongNumeric(dragCommandArray(27))
          
250       performer2ID = checkLongNumeric(dragCommandArray(28))
260       msTotalLength = checkLongNumeric(dragCommandArray(30))
270       endCue = checkLongNumeric(dragCommandArray(31))
          
280       If flag <> "S" Then Exit Sub
          
290       Select Case whereDragTo
              Case "clx"
300               txtMetaData_07_CLX(Index).Tag = ID
310               txtMetaData_07_CLX(Index).text = title
                  
320               btnMetaData_07_CLXListen(Index).Enabled = True
330               btnMetaData_07_CLXDelete(Index).Enabled = True
340       End Select
          
350   Exit Sub
ErrorHandler:
360       Call ErrorLogWrite("ERR", "extractDragCommandOwnMetaData" & Err.Number)
End Sub

''********************************************************************************
''********************************************************************************
''*** ADD NEW BUTTONS
''********************************************************************************
''********************************************************************************
'Private Function getLabelCaptionByTag(ByVal Index As Integer) As String
'On Error GoTo ErrorHandler
'
'    Dim i As Integer
'
'    Select Case Index
'        Case 0
'            For i = selAsxComponent.LBound To selAsxComponent.UBound
'                getLabelCaptionByTag = selAsxComponent.Tag
'            Next i
'
'ErrorExiting:
'    Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "getLabelCaptionByTag: " & Err.Number & "  " & Err.Description & Erl)
'    Resume ErrorExiting
'End Function

Private Sub btnListenSound_Click()
On Error GoTo ErrorHandler
     
    If pflOn = True Then
        Call OffPFL
    Else
        Call playSinglePFL("metadata", metaDataFlagIs, 0, _
                            txtMetaData_00_Path, _
                            txtMetaData_00_Title(0).text, _
                            checkLongNumeric(txtMetaData_07_StartCue.Tag) / 1000, _
                            checkLongNumeric(txtMetaData_07_Intro1.Tag) / 1000, _
                            checkLongNumeric(txtMetaData_07_NextCue.Tag) / 1000, _
                            checkNumeric(txtMetaData_07_Volume.Tag))
    End If
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnListenSound_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnExportSound_Click()
On Error GoTo ErrorHandler
    
    Dim thisTitle As String
    
    Select Case metaDataFlagIs
        Case "D"
            thisTitle = cboMetaData_00_Performer(1).text & " - " & txtMetaData_00_Title(0).text
        Case Else
            thisTitle = txtMetaData_00_Title(0).text
    End Select
    
    Call exportThisSound(txtMetaData_00_Path.text, thisTitle)
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnExportSound_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'************************************************************************************************
'*** 00_basic
'************************************************************************************************
Private Sub resetComponents_MetaData_00()
On Error GoTo ErrorHandler
    
    'btnAddNewMetaData_00_TitleType.Visible = True
    'cboMetaData_00_TitleType.Visible = True
    
    btnAddNewMetaData_07_Style.Visible = True
    cboMetaData_07_Style.Visible = True
            
    btnAddNewMetaData_00_Language.Visible = True
    cboMetaData_00_Language.Visible = True
    
    btnAddNewMetaData_00_Performer(1).Visible = True
    cboMetaData_00_Performer(1).Visible = True
            
    btnAddNewMetaData_00_Performer(2).Visible = True
    cboMetaData_00_Performer(2).Visible = True
    
    btnAddNewMetaData_00_Performer(3).Visible = True
    cboMetaData_00_Performer(3).Visible = True
    
    btnAddNewMetaData_00_Album.Visible = True
    cboMetaData_00_Album.Visible = True
    
    btnAddNewMetaData_00_Publisher.Visible = True
    cboMetaData_00_Publisher.Visible = True
    
    btnAddNewMetaData_00_Author(1).Visible = True
    cboMetaData_00_Author(1).Visible = True
    
    btnAddNewMetaData_00_Author(2).Visible = True
    cboMetaData_00_Author(2).Visible = True
    
    btnAddNewMetaData_00_Author(3).Visible = True
    cboMetaData_00_Author(3).Visible = True
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resetComponents_MetaData_00: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'Private Sub btnAddNewMetaData_00_TitleType_Click()
'On Error GoTo ErrorHandler
'
'    resetComponents_MetaData_00
'
'    With txtAddNewMetaData_00
'        .text = ""
'        .Tag = "00_TitleType"
'        .top = txtMetaData_00_TitleType.top
'        .Left = txtMetaData_00_TitleType.Left
'        .Visible = True
'        .ZOrder 0
'        .SetFocus
'    End With
'
'    btnAddNewMetaData_00_TitleType.Visible = False
'    btnAddNewMetaData_00_OKCancel(0).Visible = True: btnAddNewMetaData_00_OKCancel(0).top = txtMetaData_00_TitleType.top
'    btnAddNewMetaData_00_OKCancel(1).Visible = True: btnAddNewMetaData_00_OKCancel(1).top = txtMetaData_00_TitleType.top
'
'    cboMetaData_00_TitleType.Visible = False
'
'    setMetaDataLayout_Form
'
'ErrorExiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_TitleType_Click: " & Err.Number & "  " & Err.Description & Erl)
'    Resume ErrorExiting
'End Sub

Private Sub btnAddNewMetaData_07_Style_Click()
10    On Error GoTo ErrorHandler
          
20        resetComponents_MetaData_00
          
          
40        With txtAddNewMetaData_00
50            .text = ""
60            .Tag = "07_Style"
70            .top = txtMetaData_07_Style.top
80            .Left = txtMetaData_07_Style.Left
90            .Visible = True
100           .ZOrder 0
110           .SetFocus
120       End With
          
          'fraCategorySettings(0).Width = fraCategorySettings(0).Width - (btnAddNewMetaData_07_Style.Width + 10)
          
130       btnAddNewMetaData_07_Style.Visible = False
140       btnAddNewMetaData_00_OKCancel(0).Visible = True: btnAddNewMetaData_00_OKCancel(0).top = txtMetaData_07_Style.top
150       btnAddNewMetaData_00_OKCancel(1).Visible = True: btnAddNewMetaData_00_OKCancel(1).top = txtMetaData_07_Style.top
160       btnAddNewMetaData_00_OKCancel(0).ZOrder 0
          btnAddNewMetaData_00_OKCancel(1).ZOrder 0  '' show over fraCategorySettings(0)
          
170       cboMetaData_07_Style.Visible = False
          
180       setMetaDataLayout_Form

ErrorExiting:
190       Exit Sub
ErrorHandler:
200       Call ErrorLogWrite("ERR", "btnAddNewMetaData_07_Style_Click: " & Err.Number & "  " & Err.Description & Erl)
210       Resume ErrorExiting
End Sub


Private Sub btnAddNewMetaData_00_Language_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_00
    
    With txtAddNewMetaData_00
        .text = ""
        .Tag = "00_Language"
        .top = txtMetaData_00_Language.top
        .Left = txtMetaData_00_Language.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_00_Language.Visible = False
    btnAddNewMetaData_00_OKCancel(0).Visible = True: btnAddNewMetaData_00_OKCancel(0).top = txtMetaData_00_Language.top
    btnAddNewMetaData_00_OKCancel(1).Visible = True: btnAddNewMetaData_00_OKCancel(1).top = txtMetaData_00_Language.top
    
    cboMetaData_00_Language.Visible = False
    
    setMetaDataLayout_Form

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_Language_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_00_Performer_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_00
    
    With txtAddNewMetaData_00
        .text = ""
        Select Case Index
            Case 1
                .Tag = "00_Performer1"
            Case 2
                .Tag = "00_Performer2"
            Case 3
                .Tag = "00_Performer3"
        End Select
        
        
        .top = txtMetaData_00_Performer(Index).top
        .Left = txtMetaData_00_Performer(Index).Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_00_Performer(Index).Visible = False
    
    With btnAddNewMetaData_00_OKCancel(0)
        .Visible = True: .top = txtMetaData_00_Performer(Index).top
    End With
    
    With btnAddNewMetaData_00_OKCancel(1)
        .Visible = True: .top = txtMetaData_00_Performer(Index).top
    End With
    
    cboMetaData_00_Performer(Index).Visible = False
    
    setMetaDataLayout_Form

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_Performer_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_00_AdditionalPerformers_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_00
    
    With txtAddNewMetaData_00
        .text = ""
        .Tag = "00_AdditionalPerformers"
        .top = txtMetaData_00_AdditionalPerformers.top
        .Left = txtMetaData_00_AdditionalPerformers.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_00_AdditionalPerformers.Visible = False
    
    With btnAddNewMetaData_00_OKCancel(0)
        .Visible = True: .top = txtMetaData_00_AdditionalPerformers.top
    End With
    
    With btnAddNewMetaData_00_OKCancel(1)
        .Visible = True: .top = txtMetaData_00_AdditionalPerformers.top
    End With
    
    setMetaDataLayout_Form

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_AdditionalPerformers_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_00_Album_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_00
    
    With txtAddNewMetaData_00
        .text = ""
        .Tag = "00_Album"
        .top = txtMetaData_00_Album.top
        .Left = txtMetaData_00_Album.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_00_Album.Visible = False
    btnAddNewMetaData_00_OKCancel(0).Visible = True: btnAddNewMetaData_00_OKCancel(0).top = txtMetaData_00_Album.top
    btnAddNewMetaData_00_OKCancel(1).Visible = True: btnAddNewMetaData_00_OKCancel(1).top = txtMetaData_00_Album.top
    
    setMetaDataLayout_Form

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_Album_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_00_Publisher_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_00
    
    With txtAddNewMetaData_00
        .text = ""
        .Tag = "00_Publisher"
        .top = txtMetaData_00_Publisher.top
        .Left = txtMetaData_00_Publisher.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_00_Publisher.Visible = False
    btnAddNewMetaData_00_OKCancel(0).Visible = True: btnAddNewMetaData_00_OKCancel(0).top = txtMetaData_00_Publisher.top
    btnAddNewMetaData_00_OKCancel(1).Visible = True: btnAddNewMetaData_00_OKCancel(1).top = txtMetaData_00_Publisher.top
    
    setMetaDataLayout_Form
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_Publisher_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_00_Author_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_00
    
    With txtAddNewMetaData_00
        .text = ""
        Select Case Index
            Case 1
                .Tag = "00_Author1"
            Case 2
                .Tag = "00_Author2"
            Case 3
                .Tag = "00_Author3"
        End Select
        
        .top = txtMetaData_00_Author(Index).top
        .Left = txtMetaData_00_Author(Index).Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_00_Author(Index).Visible = False
    btnAddNewMetaData_00_OKCancel(0).Visible = True: btnAddNewMetaData_00_OKCancel(0).top = txtMetaData_00_Author(Index).top
    btnAddNewMetaData_00_OKCancel(1).Visible = True: btnAddNewMetaData_00_OKCancel(1).top = txtMetaData_00_Author(Index).top
    
    cboMetaData_00_Author(Index).Visible = False
    
    setMetaDataLayout_Form

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_Author_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub
    
Private Sub btnAddNewMetaData_00_OKCancel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim newID As Long
    
    Select Case txtAddNewMetaData_00.Tag
'        Case "00_TitleType"
'            If Index = 0 Then
'               If checkThisNewTextData("Címtípus", txtAddNewMetaData_00.text) = False Then Exit Sub
'
'               newID = AddNewMetaDataForeignData("00_TitleType")
'               If newID = 0 Then
'                    txtAddNewMetaData_00.SetFocus
'                    Exit Sub
'               End If
'
'               fillDataCombo_Songs cboMetaData_00_TitleType, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataTitleType & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
'               SelectItemDataInDBCombo cboMetaData_00_TitleType, newID
'            End If
'
'            btnAddNewMetaData_00_TitleType.Visible = True
'            cboMetaData_00_TitleType.Visible = True
'            cboMetaData_00_TitleType.SetFocus
        
        Case "07_Style"
            If Index = 0 Then
               If checkThisNewTextData(sysCaptions_common_metadata(76), txtAddNewMetaData_00.text) = False Then Exit Sub
        
               newID = AddNewMetaDataSongData("", defTblMetaDataSongStyle, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
               
               If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
               End If
               
               fillDataCombo_Songs cboMetaData_07_Style, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongStyle & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
               SelectItemDataInDBCombo cboMetaData_07_Style, newID

            End If
            
            btnAddNewMetaData_07_Style.Visible = True
            cboMetaData_07_Style.Visible = True
            cboMetaData_07_Style.SetFocus
        
        Case "00_Language"
            If Index = 0 Then
               If checkThisNewTextData(sysCaptions_common_metadata(77), txtAddNewMetaData_00.text) = False Then Exit Sub
        
               newID = AddNewMetaDataSongData("", defTblMetaDataLanguage, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
               
               If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
               End If
               
               fillDataCombo_Songs cboMetaData_00_Language, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataLanguage & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
               SelectItemDataInDBCombo cboMetaData_00_Language, newID
            End If
            
            btnAddNewMetaData_00_Language.Visible = True
            cboMetaData_00_Language.Visible = True
            cboMetaData_00_Language.SetFocus
        
        Case "00_Performer1"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(95), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Performer(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Performer(1), newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Performer(1).Visible = True
            
            cboMetaData_00_Performer(1).Visible = True
            cboMetaData_00_Performer(1).SetFocus
            
        Case "00_Performer2"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(96), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Performer(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Performer(2), newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Performer(2).Visible = True
            
            cboMetaData_00_Performer(2).Visible = True
            cboMetaData_00_Performer(2).SetFocus
        
        Case "00_Performer3"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(97), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Performer(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPerformer & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Performer(3), newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Performer(3).Visible = True
            
            cboMetaData_00_Performer(3).Visible = True
            cboMetaData_00_Performer(3).SetFocus
        
        Case "00_Album"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(101), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataMedia, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Album, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataMedia & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Album, newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Album.Visible = True
            
            cboMetaData_00_Album.Visible = True
            cboMetaData_00_Album.SetFocus
            
        Case "00_Publisher"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(103), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataPublisher, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Publisher, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPublisher & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Publisher, newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Publisher.Visible = True
            
            cboMetaData_00_Publisher.Visible = True
            cboMetaData_00_Publisher.SetFocus
        
        Case "00_Author1"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(104), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataAuthor, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Author(1), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Author(1), newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Author(1).Visible = True
            
            cboMetaData_00_Author(1).Visible = True
            cboMetaData_00_Author(1).SetFocus
        
        Case "00_Author2"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(105), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataAuthor, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Author(2), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Author(2), newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Author(2).Visible = True
            
            cboMetaData_00_Author(2).Visible = True
            cboMetaData_00_Author(2).SetFocus
        
        Case "00_Author3"
            If Index = 0 Then
                If checkThisNewTextData(sysCaptions_common_metadata(106), txtAddNewMetaData_00.text) = False Then Exit Sub

                newID = AddNewMetaDataSongData("", defTblMetaDataAuthor, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_00.text, 0))
                If newID = 0 Then
                    txtAddNewMetaData_00.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_00_Author(3), "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataAuthor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_00_Author(3), newID
            End If
            
            txtAddNewMetaData_00.Visible = False
            
            btnAddNewMetaData_00_Author(3).Visible = True
            
            cboMetaData_00_Author(3).Visible = True
            cboMetaData_00_Author(3).SetFocus
    End Select
    
    ' common
    txtAddNewMetaData_00.Tag = ""
    txtAddNewMetaData_00.Visible = False
    
    btnAddNewMetaData_00_OKCancel(0).Visible = False
    btnAddNewMetaData_00_OKCancel(1).Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_00_OKCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub


'************************************************************************************************
'*** 01_contents
'************************************************************************************************
Private Sub resetComponents_MetaData_01()
On Error GoTo ErrorHandler
           
    btnAddNewMetaData_01_Genre.Visible = True
    cboMetaData_01_Genre.Visible = True
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resetComponents_MetaData_00: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_01_Genre_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_01
    
    With txtAddNewMetaData_01
        .text = ""
        .Tag = "01_Genre"
        .top = txtMetaData_01_Genre.top
        .Left = txtMetaData_01_Genre.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_01_Genre.Visible = False
    btnAddNewMetaData_01_OKCancel(0).Visible = True: btnAddNewMetaData_01_OKCancel(0).top = txtMetaData_01_Genre.top
    btnAddNewMetaData_01_OKCancel(1).Visible = True: btnAddNewMetaData_01_OKCancel(1).top = txtMetaData_01_Genre.top
    
    cboMetaData_01_Genre.Visible = False
    
    
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_01_Genre_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_01_OKCancel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim newID As Long
    
    Select Case txtAddNewMetaData_01.Tag
        Case "01_Genre"
            If Index = 0 Then
                If checkThisNewTextData("Mûfaj", txtAddNewMetaData_01.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("01_Genre")
                If newID = 0 Then
                    txtAddNewMetaData_01.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_01_Genre, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataGenre & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_01_Genre, newID
            End If
            
            txtAddNewMetaData_01.Visible = False
            
            btnAddNewMetaData_01_Genre.Visible = True
            btnAddNewMetaData_01_OKCancel(0).Visible = False
            btnAddNewMetaData_01_OKCancel(1).Visible = False
            
            cboMetaData_01_Genre.Visible = True
            cboMetaData_01_Genre.SetFocus
            
    End Select
    
    ' common
    txtAddNewMetaData_01.Tag = ""
    txtAddNewMetaData_01.Visible = False
    
    btnAddNewMetaData_01_OKCancel(0).Visible = False
    btnAddNewMetaData_01_OKCancel(1).Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_01_OKCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub cmdPicture_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim thisPerformerID As Long
    Dim thisSongID As Long
    
    Dim thisVoiceID As Long
    
    Dim selImageFile As String
    Dim selImageToolTip As String
    Dim selectedPath As String
    Dim ans As Integer
    
    Select Case Index
        Case 0
            If metaDataFlagIs = "D" Then
                thisPerformerID = getDataCBO_ID(cboMetaData_00_Performer(1))
                
                selImageFile = defArtistPicturePath & get42SoundPath("P", thisPerformerID) & ".jpg"
                selImageToolTip = "P" & Format(thisPerformerID, "0000000") & ".jpg"
                If sFileExist(selImageFile) = True Then
                    ans = MsgBox("Biztos lecseréli az elõadó képét?" & vbNewLine & _
                        "Vigyázat! Minden " & cboMetaData_00_Performer(1).text & " dalnál le lesz cserélve az elõadó képe!", vbOKCancel + vbQuestion, defApplicationName)
                        
                    If ans = vbCancel Then Exit Sub
                End If
            Else
                thisVoiceID = metaDataActualID_Voice
                
                selImageFile = defVoicePicturePath & get42SoundPath("V", thisVoiceID) & ".jpg"
                selImageToolTip = "P" & Format(thisVoiceID, "0000000") & ".jpg"
                
                If sFileExist(selImageFile) = True Then
                    ans = MsgBox("Biztos lecseréli a voice képét?", vbOKCancel + vbQuestion, defApplicationName)
                        
                    If ans = vbCancel Then Exit Sub
                End If
            End If
        Case 1
            thisSongID = metaDataActualID_Song_DataID
            
            selImageFile = defSongPicturePath & get42SoundPath("S", thisSongID) & ".jpg"
            selImageToolTip = "S" & Format(thisSongID, "0000000") & ".jpg"
            
            If sFileExist(selImageFile) = True Then
                ans = MsgBox("Biztos lecseréli a dal képét?", vbOKCancel + vbQuestion, defApplicationName)
                    
                If ans = vbCancel Then Exit Sub
            End If
    End Select
    
    With dlgMetaData
        .CancelError = True
        .flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
        '.Filter = sysCaptions_common_dialog(6) & " (*.*)|*.*|RTF (*.rtf)|*.rtf|Szövegfájlok(*.txt)|*.txt"
        .Filter = "Képek|*.jpg"
        
        If Index = 0 Then
            If metaDataFlagIs = "D" Then
                .DialogTitle = sysCaptions_common_metadata(206) ' "Elõadó kép kivalásztása" '"Elõadó kép kivalásztása"
                .InitDir = defArtistPictureSourcePath
                selectedPath = ExtractPath(.FileName)
                If selectedPath <> defArtistPictureSourcePath Then Call sWriteINI2("Web", "PerfPic", ExtractPath(.FileName), INIFileNameThisApp)
            Else
                .DialogTitle = sysCaptions_common_metadata(207) ' "Voice kép kivalásztása" '"Voice kép kivalásztása"
                .InitDir = defVoicePictureSourcePath
                selectedPath = ExtractPath(.FileName)
                If selectedPath <> defVoicePictureSourcePath Then Call sWriteINI2("Web", "VoicePic", ExtractPath(.FileName), INIFileNameThisApp)
            End If
        Else
             .DialogTitle = sysCaptions_common_metadata(208) ' "Dal kép kivalásztása"
             .InitDir = defSongPictureSourcePath
             selectedPath = ExtractPath(.FileName)
             If selectedPath <> defSongPictureSourcePath Then Call sWriteINI2("Web", "SongPic", ExtractPath(.FileName), INIFileNameThisApp)
        End If
        
        .ShowOpen
        
        If sFileExist(.FileName) = True Then
            If Index = 0 Then
                If metaDataFlagIs = "D" Then
                    Call MakeSureDirectoryPathExists(defArtistPicturePath)
                Else
                    Call MakeSureDirectoryPathExists(defVoicePicturePath)
                End If
            Else
                Call MakeSureDirectoryPathExists(defSongPicturePath)
            End If
            
            fraMetadataProgressbar.Visible = True
            fraMetadataProgressbar.ZOrder 0
            Call CopyFast(.FileName, selImageFile, pgbMetadata)
            fraMetadataProgressbar.Visible = False
            
            If Index = 0 Then
                lblPicture(0).Visible = False
                Call setPerformerPic(selImageFile, selImageToolTip)
            ElseIf Index = 1 Then
                lblPicture(1).Visible = False
                Call setSongPic(selImageFile, selImageToolTip)
            End If
        Else
            MsgBox "A fájl nem található:  " & .FileName, vbCritical, defApplicationName
        End If
    End With
    
Exit Sub
ErrorHandler:
    If Err.Number <> 32755 Then
        Call ErrorLogWrite("ERR", "cmdPicture_Click: " & Err.Number & "  " & Err.Description)
    End If
End Sub

'************************************************************************************************
'*** 02_msm
'************************************************************************************************
Private Sub resetComponents_MetaData_02()
On Error GoTo ErrorHandler
    
    btnAddNewMetaData_02_Contributor.Visible = True
    cboMetaData_02_Contributor.Visible = True
     
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resetComponents_MetaData_02: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_02_Contributor_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_02
    
    With txtAddNewMetaData_02
        .text = ""
        .Tag = "02_Contributor"
        .top = txtMetaData_02_Contributor.top
        .Left = txtMetaData_02_Contributor.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_02_Contributor.Visible = False
    btnAddNewMetaData_02_OKCancel(0).Visible = True: btnAddNewMetaData_02_OKCancel(0).top = txtMetaData_02_Contributor.top
    btnAddNewMetaData_02_OKCancel(1).Visible = True: btnAddNewMetaData_02_OKCancel(1).top = txtMetaData_02_Contributor.top
    
    cboMetaData_02_Contributor.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_01_Genre_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_02_OKCancel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim newID As Long
    
    Select Case txtAddNewMetaData_02.Tag
        Case "02_Contributor"
            If Index = 0 Then
                If checkThisNewTextData("Közremûködõ", txtAddNewMetaData_02.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("02_Contributor")
                If newID = 0 Then
                    txtAddNewMetaData_02.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_02_Contributor, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataContributor & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_02_Contributor, newID
            End If
             
            btnAddNewMetaData_02_Contributor.Visible = True
            
            cboMetaData_02_Contributor.Visible = True
            cboMetaData_02_Contributor.SetFocus
    End Select
    
    ' common
    txtAddNewMetaData_02.Tag = ""
    txtAddNewMetaData_02.Visible = False
    
    btnAddNewMetaData_02_OKCancel(0).Visible = False
    btnAddNewMetaData_02_OKCancel(1).Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_02_OKCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'************************************************************************************************
'*** 03_production
'************************************************************************************************
Private Sub resetComponents_MetaData_03()
On Error GoTo ErrorHandler
    
    btnAddNewMetaData_03_Source.Visible = True
    cboMetaData_03_Source.Visible = True
    
    btnAddNewMetaData_03_Source.Visible = True
    cboMetaData_03_Source.Visible = True
    
    btnAddNewMetaData_03_SourceHolder.Visible = True
    cboMetaData_03_SourceHolder.Visible = True
    
    btnAddNewMetaData_03_Quality.Visible = True
    cboMetaData_03_Quality.Visible = True
     
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resetComponents_MetaData_02: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_03_Source_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_03
    
    With txtAddNewMetaData_03
        .text = ""
        .Tag = "03_Source"
        .top = txtMetaData_03_Source.top
        .Left = txtMetaData_03_Source.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_03_Source.Visible = False
    btnAddNewMetaData_03_OKCancel(0).Visible = True: btnAddNewMetaData_03_OKCancel(0).top = txtMetaData_03_Source.top
    btnAddNewMetaData_03_OKCancel(1).Visible = True: btnAddNewMetaData_03_OKCancel(1).top = txtMetaData_03_Source.top
    
    cboMetaData_03_Source.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_03_Source_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_03_SourceHolder_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_03
    
    With txtAddNewMetaData_03
        .text = ""
        .Tag = "03_SourceHolder"
        .top = txtMetaData_03_SourceHolder.top
        .Left = txtMetaData_03_SourceHolder.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_03_SourceHolder.Visible = False
    btnAddNewMetaData_03_OKCancel(0).Visible = True: btnAddNewMetaData_03_OKCancel(0).top = txtMetaData_03_SourceHolder.top
    btnAddNewMetaData_03_OKCancel(1).Visible = True: btnAddNewMetaData_03_OKCancel(1).top = txtMetaData_03_SourceHolder.top
    
    cboMetaData_03_SourceHolder.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_03_SourceHolder_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_03_Quality_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_03
    
    With txtAddNewMetaData_03
        .text = ""
        .Tag = "03_Quality"
        .top = txtMetaData_03_Quality.top
        .Left = txtMetaData_03_Quality.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_03_Quality.Visible = False
    btnAddNewMetaData_03_OKCancel(0).Visible = True: btnAddNewMetaData_03_OKCancel(0).top = txtMetaData_03_Quality.top
    btnAddNewMetaData_03_OKCancel(1).Visible = True: btnAddNewMetaData_03_OKCancel(1).top = txtMetaData_03_Quality.top
    
    cboMetaData_03_Quality.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_03_Quality_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_03_OKCancel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim newID As Long
    
    Select Case txtAddNewMetaData_03.Tag
        Case "03_Source"
            If Index = 0 Then
                If checkThisNewTextData("Forrás", txtAddNewMetaData_03.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("03_Source")
                If newID = 0 Then
                    txtAddNewMetaData_03.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_03_Source, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSource & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_03_Source, newID
            End If
            
            btnAddNewMetaData_03_Source.Visible = True
            
            cboMetaData_03_Source.Visible = True
            cboMetaData_03_Source.SetFocus
        
        Case "03_SourceHolder"
            If Index = 0 Then
                If checkThisNewTextData("Forráshordozó", txtAddNewMetaData_03.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("03_SourceHolder")
                If newID = 0 Then
                    txtAddNewMetaData_03.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_03_SourceHolder, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSourceHolder & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_03_SourceHolder, newID
            End If
            
            btnAddNewMetaData_03_SourceHolder.Visible = True
             
            cboMetaData_03_SourceHolder.Visible = True
            cboMetaData_03_SourceHolder.SetFocus
        
        Case "03_Quality"
            If Index = 0 Then
                If checkThisNewTextData("Minõség", txtAddNewMetaData_03.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("03_Quality")
                If newID = 0 Then
                    txtAddNewMetaData_03.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_03_Quality, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataQuality & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_03_Quality, newID
            End If
            
            btnAddNewMetaData_03_Quality.Visible = True
             
            cboMetaData_03_Quality.Visible = True
            cboMetaData_03_Quality.SetFocus
    End Select
    
    ' common
    txtAddNewMetaData_03.Tag = ""
    txtAddNewMetaData_03.Visible = False
    
    btnAddNewMetaData_03_OKCancel(0).Visible = False
    btnAddNewMetaData_03_OKCancel(1).Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_03_OKCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'************************************************************************************************
'*** 05_contact
'************************************************************************************************
Private Sub resetComponents_MetaData_05()
On Error GoTo ErrorHandler
    
    btnAddNewMetaData_05_ContactType.Visible = True
    cboMetaData_05_ContactType.Visible = True
    
    btnAddNewMetaData_05_OriginPlace.Visible = True
    cboMetaData_05_OriginPlace.Visible = True
    
    btnAddNewMetaData_05_OriginTime.Visible = True
    cboMetaData_05_OriginTime.Visible = True
    
    btnAddNewMetaData_05_Rights.Visible = True
    cboMetaData_05_Rights.Visible = True
    
    btnAddNewMetaData_05_PermissionInternal.Visible = True
    cboMetaData_05_PermissionInternal.Visible = True
    
    btnAddNewMetaData_05_PermissionExternal.Visible = True
    cboMetaData_05_PermissionExternal.Visible = True
     
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resetComponents_MetaData_02: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_ContactType_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_05
    
    With txtAddNewMetaData_05
        .text = ""
        .Tag = "05_ContactType"
        .top = txtMetaData_05_ContactType.top
        .Left = txtMetaData_05_ContactType.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_05_ContactType.Visible = False
    btnAddNewMetaData_05_OKCancel(0).Visible = True: btnAddNewMetaData_05_OKCancel(0).top = txtMetaData_05_ContactType.top
    btnAddNewMetaData_05_OKCancel(1).Visible = True: btnAddNewMetaData_05_OKCancel(1).top = txtMetaData_05_ContactType.top
    
    cboMetaData_05_ContactType.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_ContactType_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_OriginPlace_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_05
    
    With txtAddNewMetaData_05
        .text = ""
        .Tag = "05_OriginPlace"
        .top = txtMetaData_05_OriginPlace.top
        .Left = txtMetaData_05_OriginPlace.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_05_OriginPlace.Visible = False
    btnAddNewMetaData_05_OKCancel(0).Visible = True: btnAddNewMetaData_05_OKCancel(0).top = txtMetaData_05_OriginPlace.top
    btnAddNewMetaData_05_OKCancel(1).Visible = True: btnAddNewMetaData_05_OKCancel(1).top = txtMetaData_05_OriginPlace.top
    
    cboMetaData_05_OriginPlace.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_OriginPlace_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_OriginTime_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_05
    
    With txtAddNewMetaData_05
        .text = ""
        .Tag = "05_OriginTime"
        .top = txtMetaData_05_OriginTime.top
        .Left = txtMetaData_05_OriginTime.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_05_OriginTime.Visible = False
    btnAddNewMetaData_05_OKCancel(0).Visible = True: btnAddNewMetaData_05_OKCancel(0).top = txtMetaData_05_OriginTime.top
    btnAddNewMetaData_05_OKCancel(1).Visible = True: btnAddNewMetaData_05_OKCancel(1).top = txtMetaData_05_OriginTime.top
    
    cboMetaData_05_OriginTime.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_OriginTime_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_Rights_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_05
    
    With txtAddNewMetaData_05
        .text = ""
        .Tag = "05_Rights"
        .top = txtMetaData_05_Rights.top
        .Left = txtMetaData_05_Rights.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_05_Rights.Visible = False
    btnAddNewMetaData_05_OKCancel(0).Visible = True: btnAddNewMetaData_05_OKCancel(0).top = txtMetaData_05_Rights.top
    btnAddNewMetaData_05_OKCancel(1).Visible = True: btnAddNewMetaData_05_OKCancel(1).top = txtMetaData_05_Rights.top
    
    cboMetaData_05_Rights.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_Rights_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_PermissionInternal_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_05
    
    With txtAddNewMetaData_05
        .text = ""
        .Tag = "05_PermissionInternal"
        .top = txtMetaData_05_PermissionInternal.top
        .Left = txtMetaData_05_PermissionInternal.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_05_PermissionInternal.Visible = False
    btnAddNewMetaData_05_OKCancel(0).Visible = True: btnAddNewMetaData_05_OKCancel(0).top = txtMetaData_05_PermissionInternal.top
    btnAddNewMetaData_05_OKCancel(1).Visible = True: btnAddNewMetaData_05_OKCancel(1).top = txtMetaData_05_PermissionInternal.top
    
    cboMetaData_05_PermissionInternal.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_PermissionInternal_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_PermissionExternal_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_05
    
    With txtAddNewMetaData_05
        .text = ""
        .Tag = "05_PermissionExternal"
        .top = txtMetaData_05_PermissionExternal.top
        .Left = txtMetaData_05_PermissionExternal.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    btnAddNewMetaData_05_PermissionExternal.Visible = False
    btnAddNewMetaData_05_OKCancel(0).Visible = True: btnAddNewMetaData_05_OKCancel(0).top = txtMetaData_05_PermissionExternal.top
    btnAddNewMetaData_05_OKCancel(1).Visible = True: btnAddNewMetaData_05_OKCancel(1).top = txtMetaData_05_PermissionExternal.top
    
    cboMetaData_05_PermissionExternal.Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_PermissionExternal_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_05_OKCancel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim newID As Long
    
    Select Case txtAddNewMetaData_05.Tag
        Case "05_ContactType"
            If Index = 0 Then
                If checkThisNewTextData("Kapcsolat típusa", txtAddNewMetaData_05.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("05_ContactType")
                If newID = 0 Then
                    txtAddNewMetaData_05.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_05_ContactType, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataContactType & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_05_ContactType, newID
            End If
            
            btnAddNewMetaData_05_ContactType.Visible = True
            
            cboMetaData_05_ContactType.Visible = True
            cboMetaData_05_ContactType.SetFocus
        
        Case "05_OriginPlace"
            If Index = 0 Then
                If checkThisNewTextData("Származási hely", txtAddNewMetaData_05.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("05_OriginPlace")
                If newID = 0 Then
                    txtAddNewMetaData_05.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_05_OriginPlace, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataOriginPlace & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_05_OriginPlace, newID
            End If
            
            btnAddNewMetaData_05_OriginPlace.Visible = True
            
            cboMetaData_05_OriginPlace.Visible = True
            cboMetaData_05_OriginPlace.SetFocus
        
        Case "05_OriginTime"
            If Index = 0 Then
                If checkThisNewTextData("Származási idõ", txtAddNewMetaData_05.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("05_OriginTime")
                If newID = 0 Then
                    txtAddNewMetaData_05.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_05_OriginTime, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataOriginTime & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_05_OriginTime, newID
            End If
           
            btnAddNewMetaData_05_OriginTime.Visible = True
            
            cboMetaData_05_OriginTime.Visible = True
            cboMetaData_05_OriginTime.SetFocus
            
        Case "05_Rights"
            If Index = 0 Then
                If checkThisNewTextData("Jogok", txtAddNewMetaData_05.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("05_Rights")
                If newID = 0 Then
                    txtAddNewMetaData_05.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_05_Rights, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataRights & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_05_Rights, newID
            End If
            
            btnAddNewMetaData_05_Rights.Visible = True
            
            cboMetaData_05_Rights.Visible = True
            cboMetaData_05_Rights.SetFocus
            
        Case "05_PermissionInternal"
            If Index = 0 Then
                If checkThisNewTextData("Jogosultság-belsõ", txtAddNewMetaData_05.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("05_PermissionInternal")
                If newID = 0 Then
                    txtAddNewMetaData_05.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_05_PermissionInternal, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPermissionInternal & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_05_PermissionInternal, newID
            End If
            
            btnAddNewMetaData_05_PermissionInternal.Visible = True
            
            cboMetaData_05_PermissionInternal.Visible = True
            cboMetaData_05_PermissionInternal.SetFocus
        
        Case "05_PermissionExternal"
            If Index = 0 Then
                If checkThisNewTextData("Jogosultság-külsõ", txtAddNewMetaData_05.text) = False Then Exit Sub

                newID = AddNewMetaDataForeignData("05_PermissionExternal")
                If newID = 0 Then
                    txtAddNewMetaData_05.SetFocus
                    Exit Sub
                End If
                
                fillDataCombo_Songs cboMetaData_05_PermissionExternal, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataPermissionExternal & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
                SelectItemDataInDBCombo cboMetaData_05_PermissionExternal, newID
            End If
            
            btnAddNewMetaData_05_PermissionExternal.Visible = True
            
            cboMetaData_05_PermissionExternal.Visible = True
            cboMetaData_05_PermissionExternal.SetFocus
    End Select
    
    ' common
    txtAddNewMetaData_05.Tag = ""
    txtAddNewMetaData_05.Visible = False
    
    btnAddNewMetaData_05_OKCancel(0).Visible = False
    btnAddNewMetaData_05_OKCancel(1).Visible = False
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_05_OKCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'07_songs
Private Sub resetComponents_MetaData_07()
On Error GoTo ErrorHandler
    
    'btnAddNewMetaData_07_MainGroup.Visible = True
    cboMetaData_07_MainGroup.Visible = True
            
    btnAddNewMetaData_07_Style.Visible = True
    cboMetaData_07_Style.Visible = True
    
    btnAddNewMetaData_07_Tempo.Visible = True
    cboMetaData_07_Tempo.Visible = True
    
    'fraCategorySettings(0).Width = cboMetaData_07_Style.Left + cboMetaData_07_Style.Width

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resetComponents_MetaData_07: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'Private Sub btnAddNewMetaData_07_MainGroup_Click()
'On Error GoTo ErrorHandler
'
'    resetComponents_MetaData_07
'
'    With txtAddNewMetaData_07
'        .text = ""
'        Select Case metaDataFlagIs
'            Case "D"
'                .Tag = "07_MainGroup_Songs"
'            Case "S"
'                .Tag = "07_MainGroup_Jingles"
'            Case "S"
'                .Tag = "07_MainGroup_CLX"
'            Case "V"
'                .Tag = "07_MainGroup_Voices"
'        End Select
'
'        .top = txtMetaData_07_MainGroup.top
'        .Left = txtMetaData_07_MainGroup.Left
'        .Visible = True
'        .ZOrder 0
'        .SetFocus
'    End With
'
'    btnAddNewMetaData_07_MainGroup.Visible = False
'    btnAddNewMetaData_07_OKCancel(0).Visible = True: btnAddNewMetaData_07_OKCancel(0).top = txtMetaData_07_MainGroup.top
'    btnAddNewMetaData_07_OKCancel(1).Visible = True: btnAddNewMetaData_07_OKCancel(1).top = txtMetaData_07_MainGroup.top
'
'    cboMetaData_07_MainGroup.Visible = False
'
'ErrorExiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "btnAddNewMetaData_07_MainGroup_Click: " & Err.Number & "  " & Err.description & Erl)
'    Resume ErrorExiting
'End Sub


Private Sub btnAddNewMetaData_07_Tempo_Click()
On Error GoTo ErrorHandler
    
    resetComponents_MetaData_07
    
    ' set main tag to
    txtAddNewMetaData_07.Tag = "07_Tempo"
    
    With txtAddNewMetaData_07_Songs
        .text = ""
        .Tag = "07_Tempo"
        .top = txtMetaData_07_Tempo.top
        .Left = txtMetaData_07_Tempo.Left
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    
    'fraCategorySettings(0).Width = fraCategorySettings(0).Width - (btnAddNewMetaData_07_Style.Width + 10)
    
    btnAddNewMetaData_07_Tempo.Visible = False
    btnAddNewMetaData_07_OKCancel(0).Visible = True: btnAddNewMetaData_07_OKCancel(0).top = fraCategorySettings(0).top + txtMetaData_07_Tempo.top
    btnAddNewMetaData_07_OKCancel(1).Visible = True: btnAddNewMetaData_07_OKCancel(1).top = fraCategorySettings(0).top + txtMetaData_07_Tempo.top
    btnAddNewMetaData_07_OKCancel(0).ZOrder 0 ' show over fraCategorySettings(0)
    
    cboMetaData_07_Tempo.Visible = False

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_07_Tempo_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnAddNewMetaData_07_OKCancel_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim newID As Long
    
    Select Case txtAddNewMetaData_07.Tag
'        Case "07_MainGroup_Songs"
'            If Index = 0 Then
'               If checkThisNewTextData("Dal kategória", txtAddNewMetaData_07.text) = False Then Exit Sub
'
'               newID = AddNewMetaDataForeignData("07_MainGroup_Songs")
'               If newID = 0 Then
'                    txtAddNewMetaData_07.SetFocus
'                    Exit Sub
'               End If
'
'               openMainGroupByFlag metaDataFlagIs, metaDataRadioOwnerIs, newID
'            End If
'
'            btnAddNewMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.SetFocus
'
'        Case "07_MainGroup_Jingles"
'            If Index = 0 Then
'               If checkThisNewTextData("Szignál kategória", txtAddNewMetaData_07.text) = False Then Exit Sub
'
'               newID = AddNewMetaDataForeignData("07_MainGroup_Jingles")
'               If newID = 0 Then
'                    txtAddNewMetaData_07.SetFocus
'                    Exit Sub
'               End If
'
'               openMainGroupByFlag metaDataFlagIs, metaDataRadioOwnerIs, newID
'            End If
'
'            btnAddNewMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.SetFocus
'
'        Case "07_MainGroup_CLX"
'            If Index = 0 Then
'               If checkThisNewTextData("CLX kategória", txtAddNewMetaData_07.text) = False Then Exit Sub
'
'               newID = AddNewMetaDataForeignData("07_MainGroup_CLX")
'               If newID = 0 Then
'                    txtAddNewMetaData_07.SetFocus
'                    Exit Sub
'               End If
'
'               openMainGroupByFlag metaDataFlagIs, metaDataRadioOwnerIs, newID
'            End If
'
'            btnAddNewMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.SetFocus
'
'        Case "07_MainGroup_Voices"
'            If Index = 0 Then
'               If checkThisNewTextData("Voice kategória", txtAddNewMetaData_07.text) = False Then Exit Sub
'
'               newID = AddNewMetaDataForeignData("07_MainGroup_Voices")
'               If newID = 0 Then
'                    txtAddNewMetaData_07.SetFocus
'                    Exit Sub
'               End If
'
'               openMainGroupByFlag metaDataFlagIs, metaDataRadioOwnerIs, newID
'            End If
'
'            btnAddNewMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.Visible = True
'            cboMetaData_07_MainGroup.SetFocus
            
        Case "07_Style"
            If Index = 0 Then
               If checkThisNewTextData(sysCaptions_common_metadata(76), txtAddNewMetaData_07_Songs.text) = False Then Exit Sub
        
               newID = AddNewMetaDataSongData("", defTblMetaDataSongStyle, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_07.text, 0))
               If newID = 0 Then
                    txtAddNewMetaData_07_Songs.SetFocus
                    Exit Sub
               End If
               
               fillDataCombo_Songs cboMetaData_07_Style, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongStyle & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
               SelectItemDataInDBCombo cboMetaData_07_Style, newID

            End If
            
            btnAddNewMetaData_07_Style.Visible = True
            cboMetaData_07_Style.Visible = True
            cboMetaData_07_Style.SetFocus
        
        Case "07_Tempo"
            If Index = 0 Then
               If checkThisNewTextData(sysCaptions_common_metadata(128), txtAddNewMetaData_07_Songs.text) = False Then Exit Sub
        
               newID = AddNewMetaDataSongData("", defTblMetaDataSongTempo, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, setDatabaseTextFieldNews(txtAddNewMetaData_07.text, 0))
               If newID = 0 Then
                    txtAddNewMetaData_07_Songs.SetFocus
                    Exit Sub
               End If
               
               fillDataCombo_Songs cboMetaData_07_Tempo, "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongTempo & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC", ""
               SelectItemDataInDBCombo cboMetaData_07_Tempo, newID

            End If
            
            btnAddNewMetaData_07_Tempo.Visible = True
            cboMetaData_07_Tempo.Visible = True
            cboMetaData_07_Tempo.SetFocus
            
        End Select
    
    ' common
    txtAddNewMetaData_07.Tag = ""
    txtAddNewMetaData_07.Visible = False
    
    
    txtAddNewMetaData_07_Songs.Tag = ""
    txtAddNewMetaData_07_Songs.Visible = False
    
    'fraCategorySettings(0).Width = cboMetaData_07_Style.Left + cboMetaData_07_Style.Width
    
    btnAddNewMetaData_07_OKCancel(0).Visible = False
    btnAddNewMetaData_07_OKCancel(1).Visible = False

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddNewMetaData_07_OKCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'**********************************************************************************************
'**********************************************************************************************
'*** day filter
'**********************************************************************************************
'**********************************************************************************************
Private Sub flxDayFilter_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    
    With flxDayFilter
        X = .MouseRow
        Y = .MouseCol
        
        If X = 0 Then
            If Y <> 0 Then .ToolTipText = .TextMatrix(0, Y) & sysCaptions_common_metadata(148) '": Bal duplaklikk: minden óra tiltása / Jobb duplaklikk: minden óra engedélyezése"
        ElseIf Y = 0 Then
            If X <> 0 Then .ToolTipText = .TextMatrix(X, 0) & sysCaptions_common_metadata(149) '"óra: Bal duplaklikk: minden nap tiltása / Jobb duplaklikk: minden nap engedélyezése"
        Else
            .ToolTipText = ""
        End If
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxDayFilter_Click: " & Err.Number)
End Sub

Private Sub flxDayFilter_Click()
On Error GoTo ErrorHandler
    
    Dim X As Integer
    Dim Y As Integer
    
    If btnVoiceSave.Enabled = False Then Exit Sub
    
    With flxDayFilter
        X = .MouseRow
        Y = .MouseCol
        
        If X = 0 Then
            If Y = 0 Then Exit Sub
            
        ElseIf Y = 0 Then
            If X = 0 Then Exit Sub
        
        Else
            .Row = X
            .Col = Y
            
            If .CellBackColor = filterColorEmpty Then
                .CellBackColor = filterColorFilled
            Else
                .CellBackColor = filterColorEmpty
            End If
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxDayFilter_Click: " & Err.Number)
End Sub

Private Sub flxDayFilter_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If btnVoiceSave.Enabled = False Then Exit Sub
    
    filterButtonClicked = Button
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxDayFilter_MouseDown: " & Err.Number)
End Sub

Private Sub flxDayFilter_DblClick()
On Error GoTo ErrorHandler
    
    Dim X As Integer
    Dim Y As Integer
    Dim i As Integer
    
    If btnVoiceSave.Enabled = False Then Exit Sub
    
    With flxDayFilter
        X = .MouseRow
        Y = .MouseCol
        
        If X = 0 Then
            If Y = 0 Then Exit Sub
            
            .Col = Y
            
            If filterButtonClicked = 1 Then
                For i = 1 To 24
                    .Row = i
                    .CellBackColor = filterColorFilled
                Next i
            Else
                For i = 1 To 24
                    .Row = i
                    .CellBackColor = filterColorEmpty
                Next i
            End If
            
        ElseIf Y = 0 Then
            If X = 0 Then Exit Sub
            
            .Row = X
            
            If filterButtonClicked = 1 Then
                For i = 1 To 7
                    .Col = i
                    .CellBackColor = filterColorFilled
                Next i
            Else
                For i = 1 To 7
                    .Col = i
                    .CellBackColor = filterColorEmpty
                Next i
            End If
         End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxDayFilter_DblClick: " & Err.Number)
End Sub

Private Sub cmdSetAllToEmpty_Click()
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    Dim lRow As Integer
    Dim lCol As Integer
    
    ans = MsgBox(sysCaptions_common_metadata(154), vbOKCancel + vbQuestion, sysCaptions_common_metadata(147))   '"Engedélyez minden napot és órát?"
    
    If ans = vbOK Then
        With flxDayFilter
            .Redraw = False
            For lRow = 1 To 24
                For lCol = 1 To 7
                    .Row = lRow
                    .Col = lCol
                    
                    .CellBackColor = filterColorEmpty
                Next lCol
            Next lRow
             .Redraw = True
        End With
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdSetAllToEmpty_Click: " & Err.Number)
End Sub

Private Sub cmdSetAllToFilled_Click()
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    Dim lRow As Integer
    Dim lCol As Integer
    
    ans = MsgBox(sysCaptions_common_metadata(155), vbOKCancel + vbQuestion, sysCaptions_common_metadata(147))
     '"Tilt minden napot és órát?"
    If ans = vbOK Then
        With flxDayFilter
            .Redraw = False
            For lRow = 1 To 24
                For lCol = 1 To 7
                    .Row = lRow
                    .Col = lCol
                    
                    .CellBackColor = filterColorFilled
                Next lCol
            Next lRow
            .Redraw = True
        End With
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cmdSetAllToFilled_Click: " & Err.Number)
End Sub


''********************************************************************************
''********************************************************************************
''*** BUTTONS
''********************************************************************************
''********************************************************************************

Private Sub btnVoiceNew_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    performMetaDataAction "new"
    
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceNew_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnVoiceChange_Click()
On Error GoTo ErrorHandler
    
    performMetaDataAction "change"
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceChange_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnVoiceCancel_Click()
On Error GoTo ErrorHandler
    
    If fraMetadataProgressbar.Visible = True Then Exit Sub
    
    performMetaDataAction "cancel"

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceCancel_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnVoiceEdit_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    performMetaDataAction "edit"
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceEdit_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnVoiceSave_Click()
On Error GoTo ErrorHandler
    
    If extIDProblem = True Then
        extIDProblem = False
        txtMetaData_00_ExtID.SetFocus
        Exit Sub
    End If
        
    If checkMetaDataFill = False Then Exit Sub
    performMetaDataAction "save"
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceSave_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnVoiceDelete_Click()
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    
    ans = MsgBox(sysCaptions_common_question(2) & vbNewLine & lblMetaDataTitle.Caption, vbOKCancel + vbQuestion, "MAM")
    
    If ans = vbOK Then performMetaDataAction "delete"

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceDelete_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub btnVoiceOK_Click()
On Error GoTo ErrorHandler
    
    If fraMetadataProgressbar.Visible = True Then Exit Sub
    
    
    If btnVoiceSave.Enabled = True Then
        If checkMetaDataFill = False Then Exit Sub
        performMetaDataAction "save"
    End If
    
    Me.Visible = False
    
    'Unload Me
    'Set frm42MetaData = Nothing
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceOK_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
On Error GoTo ErrorHandler
    
    Dim newValue As Long
    Dim Lstep As Single
    
    ' for track volume
    Dim coeff As Long
    coeff = Abs(Rotation) / Rotation
    
    Lstep = 1
    
    Select Case selScroll
        Case "clxjingles"
           With flxJinglesForCLX
                If Rotation > 0 Then
                    newValue = .TopRow - Lstep
                    If newValue < 1 Then
                        newValue = 1
                    End If
                Else
                    newValue = .TopRow + Lstep
                    If newValue > .Rows - 1 Then
                        newValue = .Rows - 1
                    End If
                End If
                .TopRow = newValue
            End With
    End Select

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnVoiceOK_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub


Private Sub Form_Resize()
On Error GoTo ErrorHandler
    
    If Me.Width < 16400 Then Me.Width = 16400
    If Me.Height < 11000 Then Me.Height = 11000
    
    If Me.WindowState = 1 Then Exit Sub
    
    setMetaDataLayout_Form
    resizeCueEditor frmEmbedCueEditor
    resizeGroupingInMetadata frmEmbedGrouping
    resizeCategorizationInMetadata frmEmbedCategorization
    
    With fraMetadataProgressbar
  .Left = (Me.Width / 2) - (.Width / 2)
  .top = (Me.Height / 2) - (.Height / 2)
    End With
    

ErrorExiting:
    Exit Sub
ErrorHandler:
    If Err.Number <> 384 Then
  Call ErrorLogWrite("ERR", "metadata resize: " & Err.Number & "  " & Err.Description)
    End If
    Resume ErrorExiting
End Sub

Public Sub openThisFileInCueEditor(openWhat As String, selID As Long, selFile As String)
On Error GoTo ErrorHandler
    
    With frmEmbedCueEditor
        'MsgBox "openThisFileInCueEditor: " & openWhat & " selID " & selID
        .Visible = True
        .setCueEditorLayoutAfterLoad -1, -1, -1
        
        whichCue = openWhat
        .cueEditorID = selID
        resizeCueEditor frmEmbedCueEditor
        Call .cueEditor_loadSound(selFile)
        
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openThisFileInCueEditor: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Public Sub LoadEmbedCueEditor()
On Error GoTo ErrorHandler
    
    SetParent frmEmbedCueEditor.hWnd, pctForm(9).hWnd
    frmEmbedCueEditor.Show

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "LoadEmbedCueEditor: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Public Sub LoadEmbedGrouping()
On Error GoTo ErrorHandler
        
    SetParent frmEmbedGrouping.hWnd, pctForm(8).hWnd
    frmEmbedGrouping.Show

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "LoadEmbedGrouping: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Public Sub LoadEmbedCategorization()
On Error GoTo ErrorHandler
        
    SetParent frmEmbedCategorization.hWnd, pctForm(11).hWnd
    frmEmbedCategorization.Show

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "LoadEmbedCategorization: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrorHandler
    
    If mainAppExited = False Then
        If fraMetadataProgressbar.Visible = True Then
            Cancel = True
            Exit Sub
        End If
        
        Me.Visible = False
        Cancel = True
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_QueryUnload: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub



Private Sub Form_Activate()
On Error GoTo ErrorHandler

    Call WheelUnHook
    If defScrollable = 1 Then
        Call WheelHook(Me)
    End If

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Metadata Activate: " & "  " & Err.Description)
    Resume ExitFromSub
End Sub

Public Sub exitMetaData()
On Error GoTo ErrorHandler
    
    Set dsCmDlg = Nothing
    
    If FormCount("frmDialogMetaData") > 0 Then
        Unload frmDialogMetaData
        Set frmDialogMetaData = Nothing
    End If
    
    If FormCount("frmEmbedCueEditor") > 0 Then
        frmEmbedCueEditor.disableCueEditorTimers

        Unload frmEmbedCueEditor
        Set frmEmbedCueEditor = Nothing
    End If
    
    If FormCount("frmEmbedGrouping") > 0 Then
        Unload frmEmbedGrouping
        Set frmEmbedGrouping = Nothing
    End If

    If FormCount("frm42SoundDatabase") > 0 Then
        Unload frm42SongDatabase
        Set frm42SongDatabase = Nothing
    End If
    
    Unload Me
    Set frm42MetaData = Nothing
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "exitMetaData: " & "  " & Err.Description & " " & Erl)
    Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    defCaptionHeight = 400
    
    AppLogWrite 3, -1, 5, "", "", 0, 0, ""
    
    '**************************************************************************
    '**************************************************************************
    setPermissionLayout_12_Mam frm42MetaData
    '**************************************************************************
    '**************************************************************************
    
    setFilterFillColors
    initDayFilterGrid "metadata load"
    setMetaDataLayout_AtStart
    initMetaData_AtStart
    setMetaDataCaptions_AtStart
    
    If metaDataFlagIs <> "C" Then
        btnMenu_Click 0
    Else
        btnMenu_Click 7
    End If
    
    Set frmEmbedCueEditor = New frm42NetCueEditor
    LoadEmbedCueEditor

    Set frmEmbedGrouping = New frm42NetGrouping
    LoadEmbedGrouping
    
    Set frmEmbedCategorization = New frm42NetCategorization
    LoadEmbedCategorization
    
    Amp3dj1.InitDJSystem 1, Me.hWnd, 0, 0, 0, 0
    Amp3dj1.SetAutomaticBPM BOOL_FALSE

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "metadata load: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
