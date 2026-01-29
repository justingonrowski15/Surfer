VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frm42MetaDataSearchForm 
   Caption         =   "Keresés"
   ClientHeight    =   8790
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   17040
   Icon            =   "frm42MetaDataSearchForm.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8790
   ScaleWidth      =   17040
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pctTop 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   0
      ScaleHeight     =   585
      ScaleWidth      =   17010
      TabIndex        =   128
      Top             =   0
      Width           =   17040
      Begin AIFCmp1.asxToolButton btnSearchFlagButton 
         Height          =   345
         Index           =   0
         Left            =   360
         Top             =   120
         Width           =   345
         _ExtentX        =   609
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
      Begin AIFCmp1.asxToolButton btnSearchFlagButton 
         Height          =   345
         Index           =   1
         Left            =   840
         Top             =   120
         Width           =   345
         _ExtentX        =   609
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
      Begin AIFCmp1.asxToolButton btnSearchFlagButton 
         Height          =   345
         Index           =   2
         Left            =   1800
         Top             =   120
         Visible         =   0   'False
         Width           =   345
         _ExtentX        =   609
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
      Begin AIFCmp1.asxToolButton btnSearchFlagButton 
         Height          =   345
         Index           =   3
         Left            =   1320
         Top             =   120
         Width           =   345
         _ExtentX        =   609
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
      Begin AIFCmp1.asxToolButton btnSearchNow 
         Height          =   345
         Left            =   3120
         Top             =   120
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   609
         BackColor       =   8421376
         HighlightColor  =   16777215
         HighlightDkColor=   16777215
         ShadowColor     =   16777215
         ShadowDkColor   =   16777215
         BorderStyle     =   3
         Caption         =   "KERES"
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
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   8175
      LargeChange     =   1000
      Left            =   15600
      Max             =   2000
      SmallChange     =   10
      TabIndex        =   129
      Top             =   600
      Width           =   255
   End
   Begin VB.PictureBox pctSearchForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8295
      Index           =   1
      Left            =   0
      ScaleHeight     =   8295
      ScaleWidth      =   15015
      TabIndex        =   130
      Top             =   720
      Width           =   15015
      Begin VB.CheckBox chkMetaData_03_DataCreationDate 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12600
         TabIndex        =   100
         Top             =   480
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_06_AdditionalInformation 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   127
         Top             =   6720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_06_JobNumber 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   125
         Top             =   6240
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataModifyDate 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12600
         TabIndex        =   109
         Top             =   2760
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_CopyrightExpirationDate 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12600
         TabIndex        =   123
         Top             =   5760
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_ValidityDate 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   12600
         TabIndex        =   120
         Top             =   5280
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_Reviewer 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   117
         Top             =   4800
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataModifyUser 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   115
         Top             =   4200
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataModifyMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   113
         Top             =   3720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataModifyComputer 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   111
         Top             =   3240
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataCreationUser 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   106
         Top             =   1920
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataCreationMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   104
         Top             =   1440
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_DataCreationComputer 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   102
         Top             =   960
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_ArchiveRecorder 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   97
         Top             =   6720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_MFNID 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   95
         Top             =   6240
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_Quality 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   93
         Top             =   5760
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_SourceHolder 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   139
         Top             =   5280
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_Source 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   91
         Top             =   4800
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordModifyUser 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   89
         Top             =   4200
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordModifyMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   87
         Top             =   3720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordModifyComputer 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   85
         Top             =   3240
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordModifyDate 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5520
         TabIndex        =   83
         Top             =   2760
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecorderUser 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   80
         Top             =   1920
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   78
         Top             =   1440
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordComputer 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   76
         Top             =   960
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_03_RecordDate 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5520
         TabIndex        =   74
         Top             =   480
         Width           =   375
      End
      Begin VB.TextBox txtMetaData_06_AdditionalInformation 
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
         Left            =   8880
         MaxLength       =   60
         TabIndex        =   126
         Top             =   6720
         Width           =   4815
      End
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
         Left            =   8880
         MaxLength       =   60
         TabIndex        =   124
         Top             =   6240
         Width           =   4815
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
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   94
         Top             =   6240
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_DataModifyComputer 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   110
         Top             =   3240
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_DataModifyMode 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   112
         Top             =   3720
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_DataCreationComputer 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   101
         Top             =   960
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_DataCreationMode 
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
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   103
         Top             =   1440
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_RecordModifyComputer 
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
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   84
         Top             =   3240
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_RecordModifyMode 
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
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   86
         Top             =   3720
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_RecordComputer 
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
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   75
         Top             =   960
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_03_RecordMode 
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
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   60
         TabIndex        =   77
         Top             =   1440
         Width           =   4815
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   255
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_03_RecordHead"
         Top             =   120
         Width           =   1455
         _ExtentX        =   2566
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
         Height          =   360
         Index           =   2
         Left            =   240
         Tag             =   "lblMetaData_03_RecordComputer"
         Top             =   960
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   1440
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_03_RecordDate"
         Top             =   480
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel asxMetaData_03_RecordDateFrom 
         Height          =   360
         Left            =   1800
         Top             =   480
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_RecordDateFrom 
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
         Left            =   3120
         TabIndex        =   72
         Top             =   480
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_RecordDateTo 
         Height          =   360
         Left            =   3720
         Top             =   480
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_RecordDateTo 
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
         Left            =   5040
         TabIndex        =   73
         Top             =   480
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   6
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyDate"
         Top             =   2760
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   7
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyComputer"
         Top             =   3240
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   3720
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   5
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModify_Head"
         Top             =   2400
         Width           =   1455
         _ExtentX        =   2566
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
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   9
         Left            =   240
         Tag             =   "lblMetaData_03_RecordModifyUser"
         Top             =   4200
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_03_RecorderUser 
         Height          =   360
         Left            =   1800
         TabIndex        =   79
         Top             =   1920
         Width           =   4815
         _ExtentX        =   8493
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
      Begin MSDataListLib.DataCombo cboMetaData_03_RecordModifyUser 
         Height          =   360
         Left            =   1800
         TabIndex        =   88
         Top             =   4200
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel asxMetaData_03_RecordModifyDateFrom 
         Height          =   360
         Left            =   1800
         Top             =   2760
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_RecordModifyDateFrom 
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
         Left            =   3120
         TabIndex        =   81
         Top             =   2760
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_RecordModifyDateTo 
         Height          =   360
         Left            =   3720
         Top             =   2760
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_RecordModifyDateTo 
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
         Left            =   5040
         TabIndex        =   82
         Top             =   2760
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   375
         Index           =   1
         Left            =   7320
         Tag             =   "lblMetaData_03_DataCreationDate"
         Top             =   480
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel asxMetaData_03_DataCreationDateFrom 
         Height          =   360
         Left            =   8880
         Top             =   480
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin AIFCmp1.asxPanel asxMetaData_03_DataModifyDateFrom 
         Height          =   360
         Left            =   8880
         Top             =   2760
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
         Height          =   375
         Index           =   4
         Left            =   7320
         Tag             =   "lblMetaData_03_DataCreationUser"
         ToolTipText     =   "Leíró adatok rögzítõje"
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Rögzítõ"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   9
         Left            =   7320
         Tag             =   "lblMetaData_03_DataModifyUser"
         Top             =   4200
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   7320
         Tag             =   "lblMetaData_03_DataModifyMode"
         Top             =   3720
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   7320
         Tag             =   "lblMetaData_03_DataModifyComputer"
         Top             =   3240
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   0
         Left            =   7320
         Tag             =   "lblMetaData_03_DataCreation_Head"
         Top             =   120
         Width           =   1455
         _ExtentX        =   2566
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
         Left            =   7320
         Tag             =   "lblMetaData_03_DataCreationComputer"
         Top             =   960
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   7320
         Tag             =   "lblMetaData_03_DataCreationMode"
         Top             =   1440
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   7320
         Tag             =   "lblMetaData_03_DataModify_Head"
         Top             =   2400
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   450
         BorderStyle     =   1
         BackColor       =   8421504
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Ad. módosítása"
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
         Left            =   7320
         Tag             =   "lblMetaData_03_DataModifyDate"
         Top             =   2760
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel asxMetaData_03_DataCreationDateTo 
         Height          =   360
         Left            =   10800
         Top             =   480
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin AIFCmp1.asxPanel asxMetaData_03_DataModifyDateTo 
         Height          =   360
         Left            =   10800
         Top             =   2760
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_DataCreationDateFrom 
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
         Left            =   10200
         TabIndex        =   98
         Top             =   480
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_DataCreationDateTo 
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
         Left            =   12120
         TabIndex        =   99
         Top             =   480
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_DataModifyDateFrom 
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
         Left            =   10200
         TabIndex        =   107
         Top             =   2760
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_DataModifyDateTo 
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
         Left            =   12120
         TabIndex        =   108
         Top             =   2760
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_Quality 
         Height          =   360
         Left            =   1800
         TabIndex        =   131
         Top             =   5760
         Width           =   4815
         _ExtentX        =   8493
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
      Begin MSDataListLib.DataCombo cboMetaData_03_SourceHolder 
         Height          =   360
         Left            =   1800
         TabIndex        =   92
         Top             =   5280
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   10
         Left            =   240
         Tag             =   "lblMetaData_03_Source"
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   5280
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   5760
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_03_Source 
         Height          =   360
         Left            =   1800
         TabIndex        =   90
         Top             =   4800
         Width           =   4815
         _ExtentX        =   8493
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
         Left            =   1800
         TabIndex        =   96
         Top             =   6720
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_03_Left 
         Height          =   360
         Index           =   13
         Left            =   240
         Tag             =   "lblMetaData_03_MFNID"
         Top             =   6240
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Height          =   200
         Index           =   14
         Left            =   240
         Tag             =   "lblMetaData_03_ArchiveRecorder_1"
         ToolTipText     =   "Archív objektum rögzítõje"
         Top             =   6720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Archív objektum"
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
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_Reviewer 
         Height          =   360
         Left            =   8880
         TabIndex        =   116
         Top             =   4800
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   360
         Index           =   10
         Left            =   7320
         Tag             =   "lblMetaData_03_Reviewer"
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Height          =   200
         Index           =   15
         Left            =   240
         Tag             =   "lblMetaData_03_ArchiveRecorder_2"
         ToolTipText     =   "Archív objektum rögzítõje"
         Top             =   6900
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "rögzítõje"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   200
         Index           =   11
         Left            =   7320
         Tag             =   "lblMetaData_03_ValidityDate_1"
         Top             =   5280
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Érvényesség"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   195
         Index           =   13
         Left            =   7320
         Tag             =   "lblMetaData_03_CopyrightExpirationDate_1"
         Top             =   5760
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Szerzõi jog"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   195
         Index           =   14
         Left            =   7320
         Tag             =   "lblMetaData_03_CopyrightExpirationDate_2"
         Top             =   5940
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "lejárati dátuma"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_03_Right 
         Height          =   200
         Index           =   12
         Left            =   7320
         Tag             =   "lblMetaData_03_ValidityDate_2"
         Top             =   5460
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "dátuma"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_ValidityDateFrom 
         Height          =   360
         Left            =   8880
         Top             =   5280
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin AIFCmp1.asxPanel asxMetaData_03_CopyrightExpirationDateFrom 
         Height          =   360
         Left            =   8880
         Top             =   5760
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_ValidityDateFrom 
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
         Left            =   10200
         TabIndex        =   118
         Top             =   5280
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_CopyrightExpirationDateFrom 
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
         Left            =   10200
         TabIndex        =   121
         Top             =   5760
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin AIFCmp1.asxPanel asxMetaData_03_ValidityDateTo 
         Height          =   360
         Left            =   10800
         Top             =   5280
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin AIFCmp1.asxPanel asxMetaData_03_CopyrightExpirationDateTo 
         Height          =   360
         Left            =   10800
         Top             =   5760
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   16777215
         HighlightColor  =   8421504
         HighlightDkColor=   8421504
         ShadowColor     =   8421504
         ShadowDkColor   =   8421504
         Caption         =   "2008.12.05"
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
      Begin MSComCtl2.DTPicker dtpMetaData_03_ValidityDateTo 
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
         Left            =   12120
         TabIndex        =   119
         Top             =   5280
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSComCtl2.DTPicker dtpMetaData_03_CopyrightExpirationDateTo 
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
         Left            =   12120
         TabIndex        =   122
         Top             =   5760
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
         Format          =   51904512
         CurrentDate     =   39068
      End
      Begin MSDataListLib.DataCombo cboMetaData_03_DataCreationUser 
         Height          =   360
         Left            =   8880
         TabIndex        =   105
         Top             =   1920
         Width           =   4815
         _ExtentX        =   8493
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
      Begin MSDataListLib.DataCombo cboMetaData_03_DataModifyUser 
         Height          =   360
         Left            =   8880
         TabIndex        =   114
         Top             =   4200
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_06_Left 
         Height          =   360
         Index           =   0
         Left            =   7320
         Tag             =   "lblMetaData_06_JobNumber"
         Top             =   6240
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Height          =   200
         Index           =   1
         Left            =   7320
         Tag             =   "lblMetaData_06_AdditionalInformation_1"
         Top             =   6720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kiegészítõ "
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_06_Left 
         Height          =   200
         Index           =   2
         Left            =   7320
         Tag             =   "lblMetaData_06_AdditionalInformation_2"
         Top             =   6900
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   344
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "információk"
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
         CaptionOffsetX  =   4
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   10560
         TabIndex        =   141
         Top             =   5720
         Width           =   195
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   10560
         TabIndex        =   140
         Top             =   5240
         Width           =   195
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   10560
         TabIndex        =   135
         Top             =   2720
         Width           =   200
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   10560
         TabIndex        =   134
         Top             =   440
         Width           =   200
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3480
         TabIndex        =   133
         Top             =   2720
         Width           =   200
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3480
         TabIndex        =   132
         Top             =   440
         Width           =   200
      End
   End
   Begin VB.PictureBox pctSearchForm 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7815
      Index           =   0
      Left            =   0
      ScaleHeight     =   7815
      ScaleWidth      =   16335
      TabIndex        =   0
      Top             =   600
      Width           =   16335
      Begin VB.CheckBox chkMetaData_07_JingleIsActing_CheckBox 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   67
         Top             =   6720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_JingleIsActing 
         BackColor       =   &H80000005&
         Caption         =   "Automatikus szerkesztésben"
         Enabled         =   0   'False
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
         Left            =   8880
         TabIndex        =   66
         Top             =   6720
         Width           =   4335
      End
      Begin MSDataListLib.DataCombo cboMetaData_07_MainGroup_Voice 
         Height          =   360
         Left            =   1800
         TabIndex        =   2
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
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
         Left            =   1800
         TabIndex        =   3
         Top             =   720
         Width           =   2535
         _ExtentX        =   4471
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
      Begin MSDataListLib.DataCombo cboMetaData_07_MainGroup_Jingle 
         Height          =   360
         Left            =   1800
         TabIndex        =   4
         Top             =   720
         Width           =   3255
         _ExtentX        =   5741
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
      Begin VB.CheckBox chkMetaData_07_MainGroup_Voice 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   7440
         TabIndex        =   9
         Top             =   720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_MainGroup_CLX 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   7200
         TabIndex        =   8
         Top             =   720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_MainGroup_Jingle 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6960
         TabIndex        =   7
         Top             =   720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Language 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   46
         Top             =   2160
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_SongIsActing_CheckBox 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   71
         Top             =   7320
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_SongIsVisible_CheckBox 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   69
         Top             =   6960
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_SongIsActing 
         BackColor       =   &H80000005&
         Caption         =   "Automatikus szerkesztésben"
         Enabled         =   0   'False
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
         Left            =   8880
         TabIndex        =   70
         Top             =   7320
         Width           =   3735
      End
      Begin VB.CheckBox chkMetaData_07_SongIsVisible 
         BackColor       =   &H80000005&
         Caption         =   "Adásban látható"
         Enabled         =   0   'False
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
         Left            =   8880
         TabIndex        =   68
         Top             =   6960
         Width           =   2295
      End
      Begin VB.CheckBox chkMetaData_07_Tempo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   65
         Top             =   6480
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_Style 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   63
         Top             =   6000
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_HighCat 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   11040
         TabIndex        =   61
         Top             =   5520
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Editor1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   36
         Top             =   7200
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_02_Cast 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   34
         Top             =   6720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_02_Contributor 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   32
         Top             =   6240
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_MainGroup_Song 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   6
         Top             =   720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_07_OwnerRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   138
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtMetaData_00_YearTo 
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
         Left            =   10080
         MaxLength       =   60
         TabIndex        =   50
         Top             =   3120
         Width           =   975
      End
      Begin AIFCmp1.asxPanel lblMetaData_07_Left 
         Height          =   360
         Index           =   16
         Left            =   240
         Tag             =   "lblMetaData_00_Title"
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
         Caption         =   "Rádió"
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
         CaptionOffsetX  =   4
      End
      Begin VB.TextBox txtMetaData_02_Cast 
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
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   33
         Top             =   6720
         Width           =   4815
      End
      Begin VB.CheckBox chkMetaData_01_Description 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   30
         Top             =   5520
         Width           =   375
      End
      Begin VB.TextBox txtMetaData_01_Description 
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
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   29
         Top             =   5520
         Width           =   4815
      End
      Begin VB.CheckBox chkMetaData_01_ShortInfo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   28
         Top             =   5040
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_01_KeyWords 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   26
         Top             =   4560
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_01_Genre 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   24
         Top             =   4080
         Width           =   375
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
         Height          =   360
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   25
         Top             =   4560
         Width           =   4815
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
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   27
         Top             =   5040
         Width           =   4815
      End
      Begin VB.CheckBox chkMetaData_01_Text 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   22
         Top             =   3600
         Width           =   375
      End
      Begin VB.TextBox txtMetaData_01_Text 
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
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   21
         Top             =   3600
         Width           =   4815
      End
      Begin VB.CheckBox chkMetaData_00_Author3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   59
         Top             =   5040
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Author2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   57
         Top             =   4560
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Author1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   55
         Top             =   4080
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Publisher 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   53
         Top             =   3600
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Year 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   11160
         TabIndex        =   51
         Top             =   3120
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Album 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   48
         Top             =   2640
         Width           =   375
      End
      Begin VB.TextBox txtMetaData_00_YearFrom 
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
         Left            =   8880
         MaxLength       =   60
         TabIndex        =   49
         Top             =   3120
         Width           =   975
      End
      Begin VB.CheckBox chkMetaData_00_Role 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   11700
         TabIndex        =   44
         Top             =   1680
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Performer3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   42
         Top             =   1200
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Performer2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   40
         Top             =   720
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Performer1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   13800
         TabIndex        =   38
         Top             =   240
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Length 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4080
         TabIndex        =   20
         Top             =   3120
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_ExtID 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4800
         TabIndex        =   17
         Top             =   2640
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_Version 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   15
         Top             =   2160
         Width           =   375
      End
      Begin VB.CheckBox chkMetaData_00_AlternativeTitle 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   13
         Top             =   1680
         Width           =   375
      End
      Begin MSMask.MaskEdBox mboMetaData_00_LengthFrom 
         Height          =   360
         Left            =   1800
         TabIndex        =   18
         Top             =   3120
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtMetaData_00_Version 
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
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   14
         Top             =   2160
         Width           =   4815
      End
      Begin VB.TextBox txtMetaData_00_AlternativeTitle 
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
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   12
         Top             =   1680
         Width           =   4815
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
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   16
         Top             =   2640
         Width           =   2895
      End
      Begin VB.CheckBox chkMetaData_00_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   6720
         TabIndex        =   11
         Top             =   1200
         Width           =   375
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
         Left            =   1800
         MaxLength       =   60
         TabIndex        =   10
         Top             =   1200
         Width           =   4815
      End
      Begin AIFCmp1.asxPanel lblMetaData_00_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_00_Title"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   2160
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   13
         Left            =   240
         Tag             =   "lblMetaData_00_Version"
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   9
         Left            =   240
         Tag             =   "lblMetaData_00_Length"
         Top             =   3120
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSMask.MaskEdBox mboMetaData_00_LengthTo 
         Height          =   360
         Left            =   3000
         TabIndex        =   19
         Top             =   3120
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Editor1 
         Height          =   360
         Left            =   1800
         TabIndex        =   35
         Top             =   7200
         Width           =   4815
         _ExtentX        =   8493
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
         Index           =   7
         Left            =   240
         Tag             =   "lblMetaData_00_Editor1"
         Top             =   7200
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_00_Performer 
         Height          =   360
         Index           =   1
         Left            =   8880
         TabIndex        =   37
         Top             =   240
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         BackColor       =   12632256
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Performer1 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Performer1"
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
         Caption         =   "Elõadó 1"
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
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Performer 
         Height          =   360
         Index           =   2
         Left            =   8880
         TabIndex        =   39
         Top             =   720
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Performer2 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Performer1"
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Performer3 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Performer1"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_00_Performer 
         Height          =   360
         Index           =   3
         Left            =   8880
         TabIndex        =   41
         Top             =   1200
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Role 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Performer3"
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Elõadó típus"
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
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_00_Role 
         Height          =   360
         Left            =   8880
         TabIndex        =   43
         Top             =   1680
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
      Begin MSDataListLib.DataCombo cboMetaData_00_Album 
         Height          =   360
         Left            =   8880
         TabIndex        =   47
         Top             =   2640
         Width           =   4815
         _ExtentX        =   8493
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
         Index           =   1
         Left            =   8880
         TabIndex        =   54
         Top             =   4080
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Author1 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Author1"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Author2 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Author2"
         Top             =   4560
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Author3 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Author3"
         Top             =   5040
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_00_Author 
         Height          =   360
         Index           =   2
         Left            =   8880
         TabIndex        =   56
         Top             =   4560
         Width           =   4815
         _ExtentX        =   8493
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
         Left            =   8880
         TabIndex        =   58
         Top             =   5040
         Width           =   4815
         _ExtentX        =   8493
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
      Begin MSDataListLib.DataCombo cboMetaData_00_Publisher 
         Height          =   360
         Left            =   8880
         TabIndex        =   52
         Top             =   3600
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Publisher 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_01_Publisher"
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Album 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_01_Publisher"
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Year 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_01_Publisher"
         Top             =   3120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Kiadás éve"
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
         CaptionOffsetX  =   4
      End
      Begin AIFCmp1.asxPanel lblMetaData_01_Left 
         Height          =   360
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_08_Text"
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_01_Genre 
         Height          =   360
         Left            =   1800
         TabIndex        =   23
         Top             =   4080
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_01_Right 
         Height          =   360
         Index           =   1
         Left            =   240
         Tag             =   "lblMetaData_01_Genre"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   240
         Tag             =   "lblMetaData_01_KeyWords"
         Top             =   4560
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_01_Description"
         Top             =   5040
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Index           =   3
         Left            =   240
         Tag             =   "lblMetaData_01_Description"
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_02_Contributor 
         Height          =   360
         Left            =   1800
         TabIndex        =   31
         Top             =   6240
         Width           =   4815
         _ExtentX        =   8493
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
         Index           =   0
         Left            =   240
         Tag             =   "lblMetaData_02_Contributor"
         Top             =   6240
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   240
         Tag             =   "lblMetaData_02_Cast"
         Top             =   6720
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
         Left            =   1800
         TabIndex        =   1
         Top             =   240
         Width           =   4815
         _ExtentX        =   8493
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
         Tag             =   "lblMetaData_00_Title"
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   635
         BorderStyle     =   1
         BackColor       =   14737632
         HighlightColor  =   14737632
         HighlightDkColor=   14737632
         ShadowColor     =   14737632
         ShadowDkColor   =   14737632
         Caption         =   "Fõ csoport"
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
         CaptionOffsetX  =   4
      End
      Begin MSDataListLib.DataCombo cboMetaData_07_MainGroup_Song 
         Height          =   360
         Left            =   1800
         TabIndex        =   5
         Top             =   720
         Width           =   4815
         _ExtentX        =   8493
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
      Begin MSDataListLib.DataCombo cboMetaData_07_Tempo 
         Height          =   360
         Left            =   8880
         TabIndex        =   64
         Top             =   6480
         Width           =   4815
         _ExtentX        =   8493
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
         Left            =   8880
         TabIndex        =   62
         Top             =   6000
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_07_HighCat 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Title"
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_07_HighCat 
         Height          =   360
         Left            =   8880
         TabIndex        =   60
         Top             =   5520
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
      Begin AIFCmp1.asxPanel lblMetaData_07_Style 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Title"
         Top             =   6000
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin AIFCmp1.asxPanel lblMetaData_07_Tempo 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Title"
         Top             =   6480
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin MSDataListLib.DataCombo cboMetaData_00_Language 
         Height          =   360
         Left            =   8880
         TabIndex        =   45
         Top             =   2160
         Width           =   4815
         _ExtentX        =   8493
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
      Begin AIFCmp1.asxPanel lblMetaData_00_Language 
         Height          =   360
         Left            =   7320
         Tag             =   "lblMetaData_00_Language"
         Top             =   2160
         Width           =   1455
         _ExtentX        =   2566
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
            Size            =   8.25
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
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   9885
         TabIndex        =   137
         Top             =   3075
         Width           =   195
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2800
         TabIndex        =   136
         Top             =   3100
         Width           =   195
      End
   End
End
Attribute VB_Name = "frm42MetaDataSearchForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim wheel As Long
Private lastHookedPlace As String

Public searchCallerForm As Form

Private Sub btnSearchFlagButton_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    metaDataSearchFlagIs = btnSearchFlagButton(Index).Caption
    
    Select Case metaDataSearchFlagIs
        Case "D"
            If sSourceSelectedIndex <> 0 Then searchCallerForm.performSoundSourceSelect 0, False
        Case "S"
            If sSourceSelectedIndex <> 2 Then searchCallerForm.performSoundSourceSelect 2, False
        Case "C"
            If sSourceSelectedIndex <> 3 Then searchCallerForm.performSoundSourceSelect 3, False
        Case "V"
            If sSourceSelectedIndex <> 4 Then searchCallerForm.performSoundSourceSelect 4, False
    End Select
    
    markSearchFormFlag metaDataSearchFlagIs
    setMetaDataSearchLayoutByFlag metaDataSearchFlagIs
    clearSearchComponents
    
    ' normal
    Me.WindowState = 0
    Call OnTop(frm42MetaDataSearchForm)
    Call NotOnTop(frm42MetaDataSearchForm)

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnSearchFlagButton_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub btnSearchNow_Click()
On Error GoTo ErrorHandler
    
    Dim query As String
    
    Select Case metaDataSearchFlagIs
        Case "D"
            metaDatSearchQuery(0) = Query_MetaDataSearch
            DataGetSong "SEARCHFORM"
        Case "S"
            metaDatSearchQuery(2) = Query_MetaDataSearch
            DataGetSignal "SEARCHFORM"
        Case "C"
            metaDatSearchQuery(3) = Query_MetaDataSearch
        Case "V"
            metaDatSearchQuery(4) = Query_MetaDataSearch
            DataGetVoice "SEARCHFORM"
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnSearchNow_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


'********************************************************************************************************
'********************************************************************************************************
'*** CHECKBOX
'********************************************************************************************************
'********************************************************************************************************

'********************************************************************************************************
'********************************************************************************************************
'*** pctSearchForm(0) left side
'********************************************************************************************************
'********************************************************************************************************

Private Sub chkMetaData_07_OwnerRadio_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "07_OwnerRadio", chkMetaData_07_OwnerRadio.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_MainGroup_Song_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "07_MainGroup_Song", chkMetaData_07_MainGroup_Song.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_MainGroup_Song_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_MainGroup_Jingle_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "07_MainGroup_Jingle", chkMetaData_07_MainGroup_Jingle.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_MainGroup_Jingle_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_MainGroup_CLX_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "07_MainGroup_CLX", chkMetaData_07_MainGroup_CLX.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_MainGroup_CLX_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_MainGroup_Voice_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "07_MainGroup_Voice", chkMetaData_07_MainGroup_Voice.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_MainGroup_Voice_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Title_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "00_Title", chkMetaData_00_Title.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Title_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_AlternativeTitle_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "00_AlternativeTitle", chkMetaData_00_AlternativeTitle.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_AlternativeTitle_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Version_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "00_Version", chkMetaData_00_Version.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Version_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_ExtID_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "00_ExtID", chkMetaData_00_ExtID.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_ExtID_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Length_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "00_Length", chkMetaData_00_Length.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Length_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_01_Text_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "01_Text", chkMetaData_01_Text.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_01_Text_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_01_Genre_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "01_Genre", chkMetaData_01_Genre.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_01_Genre_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_01_KeyWords_Click()
On Error GoTo ErrorHandler
    
    setSearchComponentColor "01_KeyWords", chkMetaData_01_KeyWords.value
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_01_KeyWords_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_01_ShortInfo_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "01_ShortInfo", chkMetaData_01_ShortInfo.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_01_ShortInfo_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_01_Description_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "01_Description", chkMetaData_01_Description.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_01_Description_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_02_Contributor_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "02_Contributor", chkMetaData_02_Contributor.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_02_Contributor_Click_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_02_Cast_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "02_Cast", chkMetaData_02_Cast.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_02_Cast_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Editor1_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Editor1", chkMetaData_00_Editor1.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Editor1_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'********************************************************************************************************
'********************************************************************************************************
'*** pctSearchForm(0) right side
'********************************************************************************************************
'********************************************************************************************************

Private Sub chkMetaData_00_Performer1_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Performer1", chkMetaData_00_Performer1.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Performer1_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Performer2_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Performer2", chkMetaData_00_Performer2.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Performer2_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Performer3_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Performer3", chkMetaData_00_Performer3.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Performer3_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Role_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Role", chkMetaData_00_Role.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Role_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Language_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Language", chkMetaData_00_Language.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Language_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Album_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Album", chkMetaData_00_Album.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Album_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Year_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Year", chkMetaData_00_Year.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Year_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Publisher_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Publisher", chkMetaData_00_Publisher.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Publisher_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Author1_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Author1", chkMetaData_00_Author1.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Author1_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Author2_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Author2", chkMetaData_00_Author2.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Author2_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_00_Author3_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "00_Author3", chkMetaData_00_Author3.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_00_Author3_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_HighCat_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "07_HighCat", chkMetaData_07_HighCat.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_HighCat_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub



Private Sub chkMetaData_07_Style_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "07_Style", chkMetaData_07_Style.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_Style_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_Tempo_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "07_Tempo", chkMetaData_07_Tempo.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_Tempo_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_SongIsVisible_CheckBox_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "07_SongIsVisible", chkMetaData_07_SongIsVisible_CheckBox.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_SongIsVisible_CheckBox_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_SongIsActing_CheckBox_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "07_SongIsActing", chkMetaData_07_SongIsActing_CheckBox.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_SongIsActing_CheckBox_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_07_JingleIsActing_CheckBox_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "07_JingleIsActing", chkMetaData_07_JingleIsActing_CheckBox.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_07_JingleIsActing_CheckBox_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub





Private Sub txtMetaData_00_YearFrom_Validate(Cancel As Boolean)
On Error GoTo ErrorHandler
    
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtMetaData_00_YearFrom_Validate: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub



'********************************************************************************************************
'********************************************************************************************************
'*** pctSearchForm(1) left side
'********************************************************************************************************
'********************************************************************************************************

Private Sub chkMetaData_03_RecordDate_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordDate", chkMetaData_03_RecordDate.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordDate_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecordComputer_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordComputer", chkMetaData_03_RecordComputer.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordComputer_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecordMode_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordMode", chkMetaData_03_RecordMode.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordMode_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecorderUser_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecorderUser", chkMetaData_03_RecorderUser.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecorderUser_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecordModifyDate_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordModifyDate", chkMetaData_03_RecordModifyDate.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordModifyDate_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecordModifyComputer_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordModifyComputer", chkMetaData_03_RecordModifyComputer.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordModifyComputer_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecordModifyMode_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordModifyMode", chkMetaData_03_RecordModifyMode.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordModifyMode_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_RecordModifyUser_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_RecordModifyUser", chkMetaData_03_RecordModifyUser.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_RecordModifyUser_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Private Sub chkMetaData_03_Source_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_Source", chkMetaData_03_Source.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_Source_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_SourceHolder_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_SourceHolder", chkMetaData_03_SourceHolder.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_SourceHolder_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_Quality_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_Quality", chkMetaData_03_Quality.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_Quality_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_MFNID_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_MFNID", chkMetaData_03_MFNID.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_MFNID_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_ArchiveRecorder_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_ArchiveRecorder", chkMetaData_03_ArchiveRecorder.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_ArchiveRecorder_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'********************************************************************************************************
'********************************************************************************************************
'*** pctSearchForm(1) right side
'********************************************************************************************************
'********************************************************************************************************

Private Sub chkMetaData_03_DataCreationDate_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataCreationDate", chkMetaData_03_DataCreationDate.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataCreationDate_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataCreationComputer_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataCreationComputer", chkMetaData_03_DataCreationComputer.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataCreationComputer_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataCreationMode_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataCreationMode", chkMetaData_03_DataCreationMode.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataCreationMode_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataCreationUser_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataCreationUser", chkMetaData_03_DataCreationUser.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataCreationUser_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataModifyDate_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataModifyDate", chkMetaData_03_DataModifyDate.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataModifyDate_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataModifyComputer_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataModifyComputer", chkMetaData_03_DataModifyComputer.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataModifyComputer_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataModifyMode_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataModifyMode", chkMetaData_03_DataModifyMode.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataModifyMode_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_DataModifyUser_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_DataModifyUser", chkMetaData_03_DataModifyUser.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_DataModifyUser_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_Reviewer_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_Reviewer", chkMetaData_03_Reviewer.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_Reviewer_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_ValidityDate_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_ValidityDate", chkMetaData_03_ValidityDate.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_ValidityDate_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_03_CopyrightExpirationDate_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "03_CopyrightExpirationDate", chkMetaData_03_CopyrightExpirationDate.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_03_CopyrightExpirationDate_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_06_JobNumber_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "06_JobNumber", chkMetaData_06_JobNumber.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_06_JobNumber_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkMetaData_06_AdditionalInformation_Click()
On Error GoTo ErrorHandler

    setSearchComponentColor "06_AdditionalInformation", chkMetaData_06_AdditionalInformation.value

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkMetaData_06_AdditionalInformation_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub dtpMetaData_03_RecordDateFrom_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_RecordDateFrom.Caption = FormatDateTime(dtpMetaData_03_RecordDateFrom.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_RecordDateFrom_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_RecordDateTo_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_RecordDateTo.Caption = FormatDateTime(dtpMetaData_03_RecordDateTo.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_RecordDateTo_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_RecordModifyDateFrom_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_RecordModifyDateFrom.Caption = FormatDateTime(dtpMetaData_03_RecordModifyDateFrom.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_RecordModifyDateFrom_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_RecordModifyDateTo_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_RecordModifyDateTo.Caption = FormatDateTime(dtpMetaData_03_RecordModifyDateTo.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_RecordModifyDateTo_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_DataCreationDateFrom_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_DataCreationDateFrom.Caption = FormatDateTime(dtpMetaData_03_DataCreationDateFrom.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_DataCreationDateFrom_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_DataCreationDateTo_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_DataCreationDateTo.Caption = FormatDateTime(dtpMetaData_03_DataCreationDateTo.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_DataCreationDateTo_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_DataModifyDateFrom_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_DataModifyDateFrom.Caption = FormatDateTime(dtpMetaData_03_DataModifyDateFrom.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_DataModifyDateFrom_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_DataModifyDateTo_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_DataModifyDateTo.Caption = FormatDateTime(dtpMetaData_03_DataModifyDateTo.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_DataModifyDateTo_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_ValidityDateFrom_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_ValidityDateFrom.Caption = FormatDateTime(dtpMetaData_03_ValidityDateFrom.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_ValidityDateFrom_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_ValidityDateTo_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_ValidityDateTo.Caption = FormatDateTime(dtpMetaData_03_ValidityDateTo.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_ValidityDateTo_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_CopyrightExpirationDateFrom_CloseUp()
On Error GoTo ErrorHandler

    asxMetaData_03_CopyrightExpirationDateFrom.Caption = FormatDateTime(dtpMetaData_03_CopyrightExpirationDateFrom.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_CopyrightExpirationDateFrom_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub dtpMetaData_03_CopyrightExpirationDateTo_CloseUp()

On Error GoTo ErrorHandler

    asxMetaData_03_CopyrightExpirationDateTo.Caption = FormatDateTime(dtpMetaData_03_CopyrightExpirationDateTo.value, vbShortDate)

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "dtpMetaData_03_CopyrightExpirationDateTo_CloseUp: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub Form_Resize()
On Error GoTo ErrorHandler

    If Me.WindowState = 1 Then Exit Sub
    
    resizeSearchElements
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "search form resize: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub resizeSearchElements()
On Error GoTo ErrorHandler
    
    Dim formWidth As Single
    Dim formHeight As Single
    
    If Me.Width <> 14940 Then Me.Width = 14940
    If Me.Height < 2400 Then Me.Height = 2400
    
    formWidth = Me.Width
    formHeight = Me.Height - (pctTop.Height + 400) 'defCaptionHeight)
    
    pctSearchForm(0).Width = formWidth - VScroll1.Width
    pctSearchForm(1).Width = pctSearchForm(0).Width
    pctSearchForm(1).top = pctSearchForm(0).top + pctSearchForm(0).Height
    
    With VScroll1
        .Left = Me.Width - (.Width + 120)
        .top = pctTop.Height
        .Height = formHeight
        .max = ((pctSearchForm(0).Height + pctSearchForm(1).Height) - Me.Height) + 500
    End With
     
    'Me.Caption = "Height: " & Me.Height & " LargeChange: " & VScroll1.LargeChange & " SmallChange: " & " max: " & VScroll1.max & " " & VScroll1.SmallChange & " value: " & VScroll1.value


ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeSearchElements: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
On Error GoTo ErrorHandler
    
    If Rotation < 0 Then
        wheel = wheel + 100
    Else
        wheel = wheel - 100
    End If
    
    If wheel < 0 Then wheel = 0
    If wheel > VScroll1.max Then wheel = VScroll1.max
    
    VScroll1.value = wheel
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "MetaData search form MouseWheel: " & Err.Number)
    Resume Next
End Sub

Private Sub pctSearchForm_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim thisHookedPlace As String

    thisHookedPlace = "all"

    If thisHookedPlace <> lastHookedPlace Then
        Call WheelUnHook
        Call WheelHook(Me)
        lastHookedPlace = thisHookedPlace
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "pctSearchForm_MouseMove: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub VScroll1_Change()
On Error GoTo ErrorHandler
 
    pctSearchForm(0).top = pctTop.Height + (-1 * VScroll1.value)
    pctSearchForm(1).top = pctSearchForm(0).top + pctSearchForm(0).Height

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings Player VScroll1_Scroll: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub VScroll1_Scroll()
On Error GoTo ErrorHandler
    
    wheel = VScroll1.value
'    pctSearchForm(0).top = pctTop.Height + (-2 * VScroll1.value)
'    pctSearchForm(1).top = pctSearchForm(0).top + pctSearchForm(0).Height

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("SETTINGS - ERR", "Settings Player VScroll1_Scroll: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Private Sub Form_Activate()
On Error GoTo ErrorHandler
    
    'If App.LogMode = 0 Then Exit Sub
    
    Call WheelUnHook
    If defScrollable = 1 Then
        Call WheelHook(Me)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Search Activate: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler

    With VScroll1
        .max = ((pctSearchForm(0).Height + pctSearchForm(1).Height) - Me.Height) + 500
        .SmallChange = 50
        .LargeChange = 100
        .value = VScroll1.min / 2
        wheel = VScroll1.value
    End With
    
    pctSearchForm(0).top = pctTop.top + pctTop.Height
    pctSearchForm(1).top = pctSearchForm(0).top + pctSearchForm(0).Height
    
    setPermissionLayout_12_Mam_SearchForm frm42MetaDataSearchForm
    
    initMetaDataSearch_AtStart
    setMetaDataSearchComponentsCaption
    'setMetaDataSearchComponentsCaption
    openMainGroups_Search

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "search form load: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


