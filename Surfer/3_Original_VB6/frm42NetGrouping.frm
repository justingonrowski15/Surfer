VERSION 5.00
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frm42NetGrouping 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9315
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   16320
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   621
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1088
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox pctGrouping 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   0
      Left            =   1080
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   85
      Top             =   1560
      Visible         =   0   'False
      Width           =   13455
      Begin MSMask.MaskEdBox txtGrouping_00_Songs_HourDiff 
         Height          =   375
         Left            =   9960
         TabIndex        =   116
         Top             =   7200
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         BackColor       =   8454143
         MaxLength       =   12
         Format          =   "00. hh:mm:ss"
         Mask            =   "##. ##:##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtGrouping_00_Songs_MaxFreqPerformer 
         Height          =   375
         Left            =   9960
         TabIndex        =   115
         Top             =   6720
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         BackColor       =   8454143
         MaxLength       =   12
         Format          =   "00. hh:mm:ss"
         Mask            =   "##. ##:##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtGrouping_00_Songs_MaxFreq 
         Height          =   360
         Left            =   9960
         TabIndex        =   113
         Top             =   6240
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         BackColor       =   8454143
         MaxLength       =   12
         Format          =   "00. hh:mm:ss"
         Mask            =   "##. ##:##:##"
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkGrouping_CompactingSongs 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Kompaktálás"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   7920
         TabIndex        =   111
         Top             =   6960
         Width           =   1695
      End
      Begin VB.TextBox txtGrouping_00_Songs_Set_ShortTitle 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   4800
         MaxLength       =   4
         TabIndex        =   98
         Top             =   5040
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.CheckBox chkGrouping_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   0
         Left            =   7560
         TabIndex        =   87
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin VB.TextBox txtGrouping_00_Songs_Set_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   360
         MaxLength       =   56
         TabIndex        =   86
         Top             =   5040
         Visible         =   0   'False
         Width           =   4335
      End
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_Set_OwnerRadio 
         Height          =   360
         Left            =   8280
         TabIndex        =   88
         Top             =   5040
         Visible         =   0   'False
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin AIFCmp1.asxPanel lblGroupingSongs_Left 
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
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   89
         TabStop         =   0   'False
         Top             =   240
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
      Begin AIFCmp1.asxPowerButton btnGrouping_AddNew 
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   90
         Top             =   7080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16711680
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Új kategória"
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
      Begin AIFCmp1.asxPowerButton btnGrouping_Delete 
         Height          =   375
         Index           =   0
         Left            =   1800
         TabIndex        =   91
         Top             =   7080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Kategória törlése"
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
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_EnableShortInfo 
         Height          =   360
         Left            =   6960
         TabIndex        =   99
         Top             =   5040
         Visible         =   0   'False
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSongCategory 
         Height          =   5175
         Left            =   240
         TabIndex        =   97
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_MaxFreq 
         Height          =   360
         Left            =   5280
         TabIndex        =   100
         Top             =   6240
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_MaxFreqPerformer 
         Height          =   360
         Left            =   5280
         TabIndex        =   101
         Top             =   6720
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_HourDiff 
         Height          =   360
         Left            =   5280
         TabIndex        =   102
         Top             =   7200
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_00_Songs_Compacting 
         Height          =   360
         Left            =   8640
         TabIndex        =   112
         Top             =   1800
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "00_songs"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   8400
         TabIndex        =   92
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctGrouping 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   2
      Left            =   960
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   4
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin MSDataListLib.DataCombo cboGrouping_02_Jingles_Compacting 
         Height          =   360
         Left            =   9240
         TabIndex        =   95
         Top             =   3240
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin VB.CheckBox chkGrouping_Compacting 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Kompaktálás"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   7560
         TabIndex        =   94
         Top             =   7080
         Width           =   1695
      End
      Begin VB.CheckBox chkGrouping_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   2
         Left            =   7560
         TabIndex        =   81
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin MSDataListLib.DataCombo cboGrouping_02_Jingles_Set_OwnerRadio 
         Height          =   360
         Left            =   6600
         TabIndex        =   45
         Top             =   5040
         Visible         =   0   'False
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin VB.TextBox txtGrouping_02_Jingles_Set_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         MaxLength       =   56
         TabIndex        =   46
         Top             =   5040
         Visible         =   0   'False
         Width           =   5175
      End
      Begin AIFCmp1.asxPanel lblGroupingJingles_Left 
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
      Begin MSDataListLib.DataCombo cboGrouping_02_Jingles_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   240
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxJingleGroups 
         Height          =   5175
         Left            =   240
         TabIndex        =   6
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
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
      Begin AIFCmp1.asxPowerButton btnGrouping_AddNew 
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   43
         Top             =   7080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16711680
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Új kategória"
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
      Begin AIFCmp1.asxPowerButton btnGrouping_Delete 
         Height          =   375
         Index           =   2
         Left            =   1800
         TabIndex        =   44
         Top             =   7080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Kategória törlése"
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
      Begin AIFCmp1.asxPowerButton btnGrouping_CompactingSettings 
         Height          =   375
         Left            =   9480
         TabIndex        =   96
         Top             =   7080
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   128
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Idõsávok és sorrend"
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
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "02_jingles"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   8400
         TabIndex        =   8
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.Frame fraMainProgressbar 
      BackColor       =   &H00000080&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   975
      Left            =   6600
      TabIndex        =   93
      Top             =   4440
      Visible         =   0   'False
      Width           =   5295
      Begin CCRProgressBar6.ccrpProgressBar pgbMainProgressBar 
         Height          =   315
         Left            =   120
         Top             =   480
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
         Appearance      =   2
         BackColor       =   8421504
         Caption         =   " "
         FillColor       =   14737632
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
      Begin AIFCmp1.asxPanel asxMainProgressbar 
         Height          =   330
         Left            =   0
         Top             =   0
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   582
         BorderStyle     =   4
         BackColor       =   4210752
         HighlightColor  =   8421504
         HighlightDkColor=   12632256
         ShadowColor     =   8421504
         ShadowDkColor   =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
      End
      Begin VB.Image imgMainProgressBar 
         Appearance      =   0  'Flat
         Height          =   1260
         Index           =   0
         Left            =   0
         Top             =   0
         Width           =   5340
      End
   End
   Begin VB.PictureBox pctTrash 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   4
      Left            =   960
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   58
      Top             =   1080
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CheckBox chkTrash_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   4
         Left            =   7560
         TabIndex        =   80
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin VB.Timer tmrTrashAdmin 
         Enabled         =   0   'False
         Interval        =   100
         Left            =   120
         Top             =   120
      End
      Begin AIFCmp1.asxPanel lblTrashVoice_Left 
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
      Begin MSDataListLib.DataCombo cboTrash_04_Voices_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   240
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxVoiceTrash 
         Height          =   5175
         Left            =   240
         TabIndex        =   60
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
         ForeColorSel    =   8388608
         BackColorBkg    =   -2147483643
         BackColorUnpopulated=   -2147483643
         GridColorFixed  =   -2147483630
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         HighLight       =   0
         FillStyle       =   1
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
      Begin AIFCmp1.asxPowerButton btnTrash_Restore 
         Height          =   375
         Index           =   4
         Left            =   240
         TabIndex        =   61
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   49152
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Visszaállítás"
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
      Begin AIFCmp1.asxPowerButton btnTrash_Delete 
         Height          =   375
         Index           =   4
         Left            =   2040
         TabIndex        =   62
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Végleges törlés"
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
      Begin AIFCmp1.asxPowerButton btnTrash_SendToTrash 
         Height          =   375
         Index           =   4
         Left            =   8400
         TabIndex        =   77
         Top             =   6120
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16512
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Lejárt hanganyagok küldése Trash-be"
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
      Begin VB.Label lblTrashFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "04_voices"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   9000
         TabIndex        =   63
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctTrash 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   3
      Left            =   1440
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   103
      Top             =   240
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CheckBox chkTrash_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   3
         Left            =   7560
         TabIndex        =   104
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin AIFCmp1.asxPanel lblTrashClx_Left 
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
      Begin MSDataListLib.DataCombo cboTrash_03_Clx_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   105
         TabStop         =   0   'False
         Top             =   240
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxClxTrash 
         Height          =   5175
         Left            =   240
         TabIndex        =   106
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
         ForeColorSel    =   8388608
         BackColorBkg    =   -2147483643
         BackColorUnpopulated=   -2147483643
         GridColorFixed  =   -2147483630
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         HighLight       =   0
         FillStyle       =   1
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
      Begin AIFCmp1.asxPowerButton btnTrash_Restore 
         Height          =   375
         Index           =   3
         Left            =   240
         TabIndex        =   107
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   49152
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Visszaállítás"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         HotTrackingColor=   3
         TextColor       =   16777215
      End
      Begin AIFCmp1.asxPowerButton btnTrash_Delete 
         Height          =   375
         Index           =   3
         Left            =   2040
         TabIndex        =   108
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Végleges törlés"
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
      Begin AIFCmp1.asxPowerButton btnTrash_SendToTrash 
         Height          =   375
         Index           =   3
         Left            =   8400
         TabIndex        =   109
         Top             =   6120
         Visible         =   0   'False
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16512
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Lejárt hanganyagok küldése Trash-be"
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
      Begin VB.Label lblTrashFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "03_clx"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   9000
         TabIndex        =   110
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctGrouping 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   3
      Left            =   0
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   9
      Top             =   0
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CheckBox chkGrouping_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   3
         Left            =   7560
         TabIndex        =   79
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin VB.TextBox txtGrouping_03_Clx_Set_RdsText 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   9720
         MaxLength       =   100
         TabIndex        =   50
         Top             =   6840
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.TextBox txtGrouping_03_Clx_Set_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   600
         MaxLength       =   56
         TabIndex        =   48
         Top             =   6840
         Visible         =   0   'False
         Width           =   3495
      End
      Begin AIFCmp1.asxPanel lblGroupingCLX_Left 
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
      Begin MSDataListLib.DataCombo cboGrouping_03_Clx_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   240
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
      Begin AIFCmp1.asxPowerButton btnGrouping_AddNew 
         Height          =   375
         Index           =   3
         Left            =   240
         TabIndex        =   39
         Top             =   6120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16711680
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Új kategória"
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
      Begin AIFCmp1.asxPowerButton btnGrouping_Delete 
         Height          =   375
         Index           =   3
         Left            =   1800
         TabIndex        =   40
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Kategória törlése"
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
      Begin MSDataListLib.DataCombo cboGrouping_03_Clx_Set_OwnerRadio 
         Height          =   360
         Left            =   4440
         TabIndex        =   47
         Top             =   6840
         Visible         =   0   'False
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_03_Clx_Set_ClxType 
         Height          =   360
         Left            =   7080
         TabIndex        =   49
         Top             =   6840
         Visible         =   0   'False
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxClxGroups 
         Height          =   5175
         Left            =   240
         TabIndex        =   11
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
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
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "03_clx"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   6360
         TabIndex        =   12
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctGrouping 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   8295
      Index           =   5
      Left            =   240
      ScaleHeight     =   8265
      ScaleWidth      =   14265
      TabIndex        =   3
      Top             =   240
      Visible         =   0   'False
      Width           =   14295
      Begin MSComctlLib.TreeView treeViewNews 
         Height          =   6615
         Left            =   240
         TabIndex        =   15
         Top             =   720
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   11668
         _Version        =   393217
         Style           =   7
         BorderStyle     =   1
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
      End
      Begin VB.Frame fraNewsgroups 
         Caption         =   "Hír csoport beállítások"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4815
         Left            =   5640
         TabIndex        =   24
         Top             =   720
         Width           =   8655
         Begin VB.ComboBox cboNewsOptionsIntVoiceGroups 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   2760
            Width           =   4845
         End
         Begin VB.ComboBox cboNewsOptionsCLXGroups 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            Style           =   2  'Dropdown List
            TabIndex        =   32
            Top             =   1560
            Width           =   4845
         End
         Begin VB.ComboBox cboNewsOptionsVoiceGroups 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   2160
            Width           =   4845
         End
         Begin VB.ComboBox cboNewsOptionsPrefix 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   960
            Width           =   645
         End
         Begin VB.TextBox txtNewsOptionsTitle 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            MaxLength       =   46
            TabIndex        =   29
            Top             =   360
            Width           =   5100
         End
         Begin VB.CheckBox chkNewsOptionsEnabled 
            Caption         =   "Engedélyezve"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   3360
            TabIndex        =   28
            Top             =   3360
            Width           =   3255
         End
         Begin VB.TextBox txtNewsOptionsID 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   4200
            TabIndex        =   27
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.CheckBox chkNewsOptionsCreateVoiceGroupsAutomatically 
            Caption         =   "Voice csoport automatikus készítése"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   3360
            TabIndex        =   26
            Top             =   3760
            Visible         =   0   'False
            Width           =   4935
         End
         Begin VB.PictureBox pctFillImageList 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            ForeColor       =   &H80000008&
            Height          =   280
            Left            =   960
            ScaleHeight     =   255
            ScaleWidth      =   225
            TabIndex        =   25
            Top             =   720
            Visible         =   0   'False
            Width           =   260
         End
         Begin MSComctlLib.ImageList imlNewsCategories 
            Left            =   360
            Top             =   480
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            MaskColor       =   12632256
            _Version        =   393216
         End
         Begin AIFCmp1.asxToolbar ToolbarNewsOptions 
            Height          =   375
            Left            =   5880
            Top             =   4200
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   661
            BeginProperty ToolTipFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderLeft      =   0   'False
            BorderTop       =   0   'False
            BorderRight     =   0   'False
            BorderBottom    =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Appearance      =   1
            ButtonCount     =   11
            AutoSize        =   -1  'True
            ButtonKey1      =   "gosep"
            ButtonStyle1    =   2
            ButtonKey2      =   "new"
            ButtonAlwaysShowCaption2=   -1  'True
            ButtonKey3      =   "newsep"
            ButtonStyle3    =   2
            ButtonKey4      =   "cancel"
            ButtonAlwaysShowCaption4=   -1  'True
            ButtonKey5      =   "cancelsep"
            ButtonStyle5    =   2
            ButtonKey6      =   "edit"
            ButtonAlwaysShowCaption6=   -1  'True
            ButtonKey7      =   "editsep"
            ButtonStyle7    =   2
            ButtonKey8      =   "save"
            ButtonAlwaysShowCaption8=   -1  'True
            ButtonKey9      =   "savesep"
            ButtonStyle9    =   2
            ButtonKey10     =   "delete"
            ButtonAlwaysShowCaption10=   -1  'True
            ButtonKey11     =   "deletesep"
            ButtonStyle11   =   2
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Interjúk voice csoportja"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   4
            Left            =   120
            TabIndex        =   38
            Top             =   2790
            Width           =   3075
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Mûsorelem csoport"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   600
            TabIndex        =   37
            Top             =   1620
            Width           =   2595
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Voice csoport"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   1080
            TabIndex        =   36
            Top             =   2205
            Width           =   2115
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Elõtag"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   2
            Left            =   2400
            TabIndex        =   35
            Top             =   1005
            Width           =   795
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Hír csoport"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   3
            Left            =   1560
            TabIndex        =   34
            Top             =   405
            Width           =   1635
         End
      End
      Begin VB.Frame fraCategories 
         Caption         =   "Kategória beállítások"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2415
         Left            =   5640
         TabIndex        =   16
         Top             =   5640
         Width           =   8655
         Begin VB.TextBox txtNewsGroupInCategory 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            MaxLength       =   46
            TabIndex        =   19
            Top             =   360
            Width           =   5100
         End
         Begin VB.TextBox txtNewsOptionsCategoryTitle 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3360
            MaxLength       =   46
            TabIndex        =   18
            Top             =   960
            Width           =   5100
         End
         Begin VB.TextBox txtNewsOptionsCategoryID 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   1440
            TabIndex        =   17
            Top             =   1560
            Visible         =   0   'False
            Width           =   735
         End
         Begin AIFCmp1.asxToolbar ToolbarNewsOptionsCategory 
            Height          =   375
            Left            =   6120
            Top             =   1560
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   661
            BeginProperty ToolTipFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderLeft      =   0   'False
            BorderTop       =   0   'False
            BorderRight     =   0   'False
            BorderBottom    =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Appearance      =   1
            ButtonCount     =   11
            AutoSize        =   -1  'True
            ButtonKey1      =   "gosep"
            ButtonStyle1    =   2
            ButtonKey2      =   "new"
            ButtonAlwaysShowCaption2=   -1  'True
            ButtonKey3      =   "newsep"
            ButtonStyle3    =   2
            ButtonKey4      =   "cancel"
            ButtonAlwaysShowCaption4=   -1  'True
            ButtonKey5      =   "cancelsep"
            ButtonStyle5    =   2
            ButtonKey6      =   "edit"
            ButtonAlwaysShowCaption6=   -1  'True
            ButtonKey7      =   "editsep"
            ButtonStyle7    =   2
            ButtonKey8      =   "save"
            ButtonAlwaysShowCaption8=   -1  'True
            ButtonKey9      =   "savesep"
            ButtonStyle9    =   2
            ButtonKey10     =   "delete"
            ButtonAlwaysShowCaption10=   -1  'True
            ButtonKey11     =   "deletesep"
            ButtonStyle11   =   2
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Hír csoport"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Index           =   7
            Left            =   1560
            TabIndex        =   23
            Top             =   405
            Width           =   1635
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Kategória"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   6
            Left            =   2040
            TabIndex        =   22
            Top             =   1005
            Width           =   1155
         End
         Begin VB.Label lblCategoryColor 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "SZÍN"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   375
            Left            =   3360
            TabIndex        =   21
            Top             =   1560
            Width           =   1395
         End
         Begin VB.Label lblNewsOptions 
            Alignment       =   1  'Right Justify
            Caption         =   "Szín"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   2160
            TabIndex        =   20
            Top             =   1560
            Width           =   1035
         End
      End
      Begin AIFCmp1.asxPanel lblGroupingNews_Left 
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
      Begin MSDataListLib.DataCombo cboGrouping_05_News_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   14
         Top             =   240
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
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "05_news"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   6840
         TabIndex        =   13
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctGrouping 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   4
      Left            =   3240
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   0
      Top             =   600
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CheckBox chkGrouping_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   4
         Left            =   7560
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin VB.TextBox txtGrouping_04_Voice_Set_MaxQuota 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   8280
         TabIndex        =   55
         Top             =   6840
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtGrouping_04_Voice_Set_MinQuota 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   7080
         TabIndex        =   54
         Top             =   6840
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtGrouping_04_Voice_Set_Title 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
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
         Left            =   480
         MaxLength       =   56
         TabIndex        =   52
         Top             =   6840
         Visible         =   0   'False
         Width           =   3495
      End
      Begin AIFCmp1.asxPanel lblGroupingVoice_Left 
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
      Begin MSDataListLib.DataCombo cboGrouping_04_Voices_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxVoiceGroups 
         Height          =   5175
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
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
      Begin AIFCmp1.asxPowerButton btnGrouping_AddNew 
         Height          =   375
         Index           =   4
         Left            =   240
         TabIndex        =   41
         Top             =   6120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16711680
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Új kategória"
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
      Begin AIFCmp1.asxPowerButton btnGrouping_Delete 
         Height          =   375
         Index           =   4
         Left            =   1800
         TabIndex        =   42
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Kategória törlése"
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
      Begin MSDataListLib.DataCombo cboGrouping_04_Voice_Set_OwnerRadio 
         Height          =   360
         Left            =   4320
         TabIndex        =   51
         Top             =   6840
         Visible         =   0   'False
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_04_Voice_Set_NotifyIsOn 
         Height          =   360
         Left            =   9480
         TabIndex        =   53
         Top             =   6840
         Visible         =   0   'False
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin MSDataListLib.DataCombo cboGrouping_04_Voice_Set_NotifyRecipientUser 
         Height          =   360
         Left            =   10800
         TabIndex        =   56
         Top             =   6840
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   635
         _Version        =   393216
         MatchEntry      =   -1  'True
         Appearance      =   0
         Style           =   2
         BackColor       =   8454143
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
      Begin AIFCmp1.asxPowerButton btnGrouping_SendEmailNotification 
         Height          =   375
         Index           =   4
         Left            =   11760
         TabIndex        =   57
         Top             =   6120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   128
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Értesítés most"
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
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "04_voices"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   8
         Left            =   9000
         TabIndex        =   7
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctTrash 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   2
      Left            =   1560
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   70
      Top             =   3480
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CheckBox chkTrash_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   2
         Left            =   7560
         TabIndex        =   83
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin AIFCmp1.asxPanel lblTrashJingles_Left 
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
      Begin MSDataListLib.DataCombo cboTrash_02_Jingles_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   71
         TabStop         =   0   'False
         Top             =   240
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxJinglesTrash 
         Height          =   5175
         Left            =   240
         TabIndex        =   72
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
         ForeColorSel    =   8388608
         BackColorBkg    =   -2147483643
         BackColorUnpopulated=   -2147483643
         GridColorFixed  =   -2147483630
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         HighLight       =   0
         FillStyle       =   1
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
      Begin AIFCmp1.asxPowerButton btnTrash_Restore 
         Height          =   375
         Index           =   2
         Left            =   240
         TabIndex        =   73
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   49152
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Visszaállítás"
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
      Begin AIFCmp1.asxPowerButton btnTrash_Delete 
         Height          =   375
         Index           =   2
         Left            =   2040
         TabIndex        =   74
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Végleges törlés"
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
      Begin AIFCmp1.asxPowerButton btnTrash_SendToTrash 
         Height          =   375
         Index           =   2
         Left            =   7440
         TabIndex        =   76
         Top             =   6120
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16512
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Lejárt hanganyagok küldése Trash-be"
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
      Begin VB.Label lblTrashFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "02_jingles"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   9000
         TabIndex        =   75
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.PictureBox pctTrash 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   7695
      Index           =   0
      Left            =   960
      ScaleHeight     =   7665
      ScaleWidth      =   13425
      TabIndex        =   64
      Top             =   1080
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CheckBox chkTrash_ShowOnlyOwnRadio 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Csak a rádió saját kategóriái"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Index           =   0
         Left            =   7560
         TabIndex        =   84
         TabStop         =   0   'False
         Top             =   240
         Width           =   4575
      End
      Begin AIFCmp1.asxPanel lblTrashSongs_Left 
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
      Begin MSDataListLib.DataCombo cboTrash_00_songs_OwnerRadio 
         Height          =   360
         Left            =   2160
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   240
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSongsTrash 
         Height          =   5175
         Left            =   240
         TabIndex        =   66
         Top             =   720
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   16777215
         BackColorSel    =   8454143
         ForeColorSel    =   8388608
         BackColorBkg    =   -2147483643
         BackColorUnpopulated=   -2147483643
         GridColorFixed  =   -2147483630
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         HighLight       =   0
         FillStyle       =   1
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
      Begin AIFCmp1.asxPowerButton btnTrash_Restore 
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   67
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   49152
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Visszaállítás"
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
      Begin AIFCmp1.asxPowerButton btnTrash_Delete 
         Height          =   375
         Index           =   0
         Left            =   2040
         TabIndex        =   68
         Top             =   6120
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   255
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Végleges törlés"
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
      Begin AIFCmp1.asxPowerButton btnTrash_SendToTrash 
         Height          =   375
         Index           =   0
         Left            =   8760
         TabIndex        =   78
         Top             =   6120
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   661
         FocusStyle      =   2
         BackColor       =   16512
         HighlightDkColor=   -2147483630
         ShadowColor     =   -2147483634
         BorderStyle     =   3
         Caption         =   "Lejárt hanganyagok küldése Trash-be"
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
      Begin VB.Label lblTrashFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "00_songs"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   9000
         TabIndex        =   69
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin MSMask.MaskEdBox MaskEdBox 
      Height          =   5400
      Left            =   1.49400e5
      TabIndex        =   114
      Top             =   95100
      Width           =   30825
      _ExtentX        =   54372
      _ExtentY        =   9525
      _Version        =   393216
      Appearance      =   0
      BackColor       =   8454143
      PromptChar      =   "_"
   End
End
Attribute VB_Name = "frm42NetGrouping"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim editGridRow(0 To 5) As Integer
Dim editGridCol(0 To 5) As Integer

Dim disableCBOChangeEvent(0 To 5) As Boolean
Dim groupSourceRow(0 To 5) As Long

Dim selectedGroupID(0 To 5) As Long ' for delete
Dim selectedGroupTitle(0 To 5) As String ' for delete

Private sTrashRowSong As Long
Private sTrashRowJingle As Long
Private sTrashRowClx As Long
Private sTrashRowVoice As Long




'***************************************************************************************
'*** grouping owner radio
'***************************************************************************************
Private Sub cboGrouping_00_Songs_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboGrouping_00_Songs_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboGrouping_00_Songs_OwnerRadio))
    
    groupingRadioIs(0) = ID
    DataGetMetaDataGroups

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub cboGrouping_02_Jingles_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboGrouping_02_Jingles_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboGrouping_02_Jingles_OwnerRadio))
    
    groupingRadioIs(2) = ID
    DataGetMetaDataGroups

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_02_Jingles_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub cboGrouping_03_Clx_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboGrouping_03_Clx_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboGrouping_03_Clx_OwnerRadio))
    
    groupingRadioIs(3) = ID
    DataGetMetaDataGroups

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_03_Clx_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub cboGrouping_04_Voices_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboGrouping_04_Voices_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboGrouping_04_Voices_OwnerRadio))
    
    groupingRadioIs(4) = ID
    DataGetMetaDataGroups

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voices_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub



Private Sub chkGrouping_ShowOnlyOwnRadio_Click(Index As Integer)
On Error GoTo ErrorHandler
    
        DataGetMetaDataGroups

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkGrouping_ShowOnlyOwnRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub


'***************************************************************************************
'*** grouping buttons
'***************************************************************************************

Private Sub btnGrouping_AddNew_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            addNewSongCategory
        Case 2
             addNewJingleGroup
        Case 3
            addNewClxGroup
        Case 4
            addNewVoiceGroup
    End Select
    
    'Call WriteDatabaseUpdated("uac")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnGrouping_AddNew_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnGrouping_Delete_Click(Index As Integer)
On Error GoTo ErrorHandler

    Dim ans As Integer
    
    ans = MsgBox("Törli a kategóriát?" & vbNewLine & selectedGroupTitle(Index), vbOKCancel + vbQuestion, defApplicationName)
    
    If ans <> vbOK Then Exit Sub
    
    Call setButton(btnGrouping_Delete(Index), False, btnColorRed)
    
    Select Case Index
        Case 0
            executeQuery_SQL "songs", Query_GroupDeletion("songs", selectedGroupID(0), "MAM törlés")
        Case 2
            executeQuery_SQL "structure", Query_GroupDeletion("jingles", selectedGroupID(2), "MAM törlés")
         Case 3
            executeQuery_SQL "structure", Query_GroupDeletion("clx", selectedGroupID(3), "MAM törlés")
        Case 4
            executeQuery_SQL "structure", Query_GroupDeletion("voice", selectedGroupID(4), "MAM törlés")
    End Select
    
    Call WriteDatabaseUpdated("uac")
    Refresh_Categories Index, True
    setFormBackAsActual frm42MetaData
    
    DataGetMetaDataGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnGrouping_Delete_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub addNewSongCategory()
On Error GoTo ErrorHandler
    
    Dim where As Integer
    Dim groupID As Long
    
    Dim lngStartTime As Long
    
    'Debug.Print "category: " & groupingRadioIs(0)
    
    lngStartTime = GetTickCount
    
    With flxSongCategory
        groupID = AddNewSongCategoryToDatabase(sysCaptions_common_metadata(240), groupingRadioIs(0))  'sysCaptions_common_metadata(240) = "Új dal kategória"
        
        'Debug.Print "hozzáadás: " & GetTickCount - lngStartTime
        
        DataGetMetaDataGroups
        'Debug.Print "kategóriák lekérdezése: " & GetTickCount - lngStartTime
        
        where = findNewestRecordInGrid(flxSongCategory)
        
        ' make sure it is visible
        .TopRow = where
        
        ' higlight it
        Call highlightThisRow(flxSongCategory, CLng(where), 0, -1, 1, 1)
  
        ' show title edit component
        txtGrouping_00_Songs_Set_Title.text = .TextMatrix(where, 3)
        Call GridEditText(0, flxSongCategory, txtGrouping_00_Songs_Set_Title, CLng(where), 3)
        
        Call WriteDatabaseUpdated("uac")
        
        'Refresh_Categories 0, True
        'Debug.Print "kategóriák lekérdezése a Surferben: " & GetTickCount - lngStartTime
        setFormBackAsActual frm42MetaData
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addNewSongCategory: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub addNewJingleGroup()
On Error GoTo ErrorHandler
    
    Dim where As Integer
    Dim groupID As Long
    
    With flxJingleGroups
        groupID = AddNewJingleGroupToDatabase(sysCaptions_common_metadata(241), groupingRadioIs(2)) 'Új szignál kategória
        
        DataGetMetaDataGroups
        where = findNewestRecordInGrid(flxJingleGroups)
        
        ' make sure it is visible
        .TopRow = where
        
        ' higlight it
        Call highlightThisRow(flxJingleGroups, CLng(where), 0, -1, 1, 1)
  
        ' show title edit component
        txtGrouping_02_Jingles_Set_Title.text = .TextMatrix(where, 1)
        Call GridEditText(2, flxJingleGroups, txtGrouping_02_Jingles_Set_Title, CLng(where), 1)
        
        Call WriteDatabaseUpdated("uac")
        'Refresh_Categories 2, True
        setFormBackAsActual frm42MetaData
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addNewJingleGroup: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub addNewClxGroup()
On Error GoTo ErrorHandler
    
    Dim where As Integer
    Dim groupID As Long
    
    With flxCLXGroups
        groupID = AddNewCLXGroupToDatabase(sysCaptions_common_metadata(242), groupingRadioIs(3)) '"Új clx kategória"
        
        DataGetMetaDataGroups
        where = findNewestRecordInGrid(flxCLXGroups)
        
        ' make sure it is visible
        .TopRow = where
        
        ' higlight it
        Call highlightThisRow(flxCLXGroups, CLng(where), 0, -1, 1, 1)
        
        ' show title edit component
        txtGrouping_03_Clx_Set_Title.text = .TextMatrix(where, 1)
        Call GridEditText(3, flxCLXGroups, txtGrouping_03_Clx_Set_Title, CLng(where), 1)
        
        Call WriteDatabaseUpdated("uac")
        'Refresh_Categories 3, True
        setFormBackAsActual frm42MetaData
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addNewClxGroup: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub addNewVoiceGroup()
On Error GoTo ErrorHandler

    Dim where As Integer
    Dim groupID As Long
    
    With flxVoiceGroups
        groupID = AddNewVoiceGroupToDatabase(sysCaptions_common_metadata(243), groupingRadioIs(4))  '"Új voice kategória"
        
        DataGetMetaDataGroups
        where = findNewestRecordInGrid(flxVoiceGroups)
        
        ' make sure it is visible
        .TopRow = where
        
        ' higlight it
        Call highlightThisRow(flxVoiceGroups, CLng(where), 0, -1, 1, 1)
        
        ' show title edit component
        txtGrouping_04_Voice_Set_Title.text = .TextMatrix(where, 1)
        Call GridEditText(4, flxVoiceGroups, txtGrouping_04_Voice_Set_Title, CLng(where), 1)
        
        updateVoiceGroupArraysOnChange
        
        Call WriteDatabaseUpdated("uac")
        'Refresh_Categories 4, True
        setFormBackAsActual frm42MetaData
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addNewVoiceGroup: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub







'************************************************************************************
'***
'************************************************************************************
Private Sub flxSongCategory_DblClick()
On Error GoTo ErrorHandler
    
    Dim thisCol As Integer
    Dim thisRow As Long
    Dim thisID As Long
    
    Dim thisColor As Long
    
    
    
    hideAddNewComponents "songs"
    disableCBOChangeEvent(0) = True
    
    With flxSongCategory
        thisRow = .MouseRow
        thisCol = .MouseCol
        editGridRow(0) = thisRow
        editGridCol(0) = thisCol
        
        thisID = checkLongNumeric(.TextMatrix(thisRow, 0))
        If thisID = 0 Then Exit Sub
        'If getAvailableElementBoolean(songCategoryArray_CAT_MOD, thisID) = False Then Exit Sub
       
        
        Select Case thisCol
            Case 2  ' 1=color ID, 2=color display
                thisColor = ShowColor
                If thisColor <> -1 Then
                    .TextMatrix(thisRow, 1) = thisColor
                    .Row = thisRow
                    .Col = 2
                    .CellBackColor = thisColor
                    Call executeQuery_SQL("songs", "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryColor & " = " & thisColor & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & .TextMatrix(thisRow, 0))
                End If
            Case 3  ' title
                txtGrouping_00_Songs_Set_Title.text = .TextMatrix(thisRow, 3)
                Call GridEditText(0, flxSongCategory, txtGrouping_00_Songs_Set_Title, thisRow, 3)
            
            Case 4  ' short title
                txtGrouping_00_Songs_Set_ShortTitle.text = .TextMatrix(thisRow, 4)
                Call GridEditText(0, flxSongCategory, txtGrouping_00_Songs_Set_ShortTitle, thisRow, 4)
            
            Case 6  ' 5=ID, 6=color display
                cboGrouping_00_Songs_EnableShortInfo.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_00_Songs_EnableShortInfo, .TextMatrix(thisRow, 5))
                Call GridEditCBO(0, flxSongCategory, cboGrouping_00_Songs_EnableShortInfo, thisRow, 6)
           
            Case 8  ' 7=ID, 8=Dal max. gyakoriság display
                'Old mode:
                'cboGrouping_00_Songs_MaxFreq.text = ""
                'Call SelectItemDataInDBCombo(cboGrouping_00_Songs_MaxFreq, .TextMatrix(thisRow, 7))
                'Call GridEditCBO(0, flxSongCategory, cboGrouping_00_Songs_MaxFreq, thisRow, 8)
                Call GridEditMaskEdBox(0, flxSongCategory, txtGrouping_00_Songs_MaxFreq, thisRow, 8)
                txtGrouping_00_Songs_MaxFreq.text = .TextMatrix(thisRow, 8)
            
            Case 10 ' 9=ID, 10=Elõadó max. gyako. display
                'Old mode:
                'cboGrouping_00_Songs_MaxFreqPerformer.text = ""
                'Call SelectItemDataInDBCombo(cboGrouping_00_Songs_MaxFreqPerformer, .TextMatrix(thisRow, 9))
                'Call GridEditCBO(0, flxSongCategory, cboGrouping_00_Songs_MaxFreqPerformer, thisRow, 10)
                Call GridEditMaskEdBox(0, flxSongCategory, txtGrouping_00_Songs_MaxFreqPerformer, thisRow, 10)
                txtGrouping_00_Songs_MaxFreqPerformer.text = .TextMatrix(thisRow, 10)
                
            Case 12 ' 11=ID, 12=Eltérés a tegnapitól display
                'Old mode:
                'cboGrouping_00_Songs_HourDiff.text = ""
                'Call SelectItemDataInDBCombo(cboGrouping_00_Songs_HourDiff, .TextMatrix(thisRow, 11))
                'Call GridEditCBO(0, flxSongCategory, cboGrouping_00_Songs_HourDiff, thisRow, 12)
                Call GridEditMaskEdBox(0, flxSongCategory, txtGrouping_00_Songs_HourDiff, thisRow, 12)
                txtGrouping_00_Songs_HourDiff.text = .TextMatrix(thisRow, 12)
            
            Case 14 ' 13=radioID, 14=display
                cboGrouping_00_Songs_Set_OwnerRadio.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_00_Songs_Set_OwnerRadio, .TextMatrix(thisRow, 13))
                Call GridEditCBO(0, flxSongCategory, cboGrouping_00_Songs_Set_OwnerRadio, thisRow, 14)
            
            Case 15
                     
                     
                    cboGrouping_00_Songs_Compacting.text = ""
                    
                    Select Case thisID
                        Case defCompactSongGroup(1)
                            Call SelectItemDataInDBCombo(cboGrouping_00_Songs_Compacting, 1)
                        Case defCompactSongGroup(2)
                            Call SelectItemDataInDBCombo(cboGrouping_00_Songs_Compacting, 2)
                        Case defCompactSongGroup(3)
                            Call SelectItemDataInDBCombo(cboGrouping_00_Songs_Compacting, 3)
                        Case defCompactSongGroup(4)
                            Call SelectItemDataInDBCombo(cboGrouping_00_Songs_Compacting, 4)
                        Case Else
                            Call SelectItemDataInDBCombo(cboGrouping_00_Songs_Compacting, 0)
                    End Select
                    
                    Call GridEditCBO(0, flxSongCategory, cboGrouping_00_Songs_Compacting, thisRow, 15)
            Case Else
                Exit Sub
        End Select
    End With
    
    disableCBOChangeEvent(0) = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSongCategory_DblClick: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxSongCategory_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long
    

    With flxSongCategory
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        selectedGroupID(0) = checkLongNumeric(.TextMatrix(selRow, 0))
        selectedGroupTitle(0) = .TextMatrix(selRow, 3)
    End With
    
    'Exit Sub
        
    Call highlightThisRow(flxSongCategory, selRow, 0, -1, 1, 3)
    Call setButton(btnGrouping_Delete(0), getAvailableElementBoolean(songCategoryArray_CAT_DEL, thisID), btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSongCategory_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'************************************************************************************
'***
'************************************************************************************
Private Sub flxJingleGroups_DblClick()
On Error GoTo ErrorHandler
    
    Dim thisCol As Integer
    Dim thisRow As Long
    Dim thisID As Long
    
    hideAddNewComponents "jingles"
    disableCBOChangeEvent(2) = True
    
    With flxJingleGroups
        thisRow = .MouseRow
        thisCol = .MouseCol
        editGridRow(2) = thisRow
        editGridCol(2) = thisCol
        
        thisID = checkLongNumeric(.TextMatrix(thisRow, 0))
        If thisID = 0 Then Exit Sub
        'If getAvailableElementBoolean(jingleGroupArray_CAT_MOD, thisID) = False Then Exit Sub
        
        Select Case thisCol
            Case 1
                txtGrouping_02_Jingles_Set_Title.text = .TextMatrix(thisRow, 1)
                Call GridEditText(2, flxJingleGroups, txtGrouping_02_Jingles_Set_Title, thisRow, 1)
            Case 4
                cboGrouping_02_Jingles_Set_OwnerRadio.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_02_Jingles_Set_OwnerRadio, .TextMatrix(thisRow, 3))
                Call GridEditCBO(2, flxJingleGroups, cboGrouping_02_Jingles_Set_OwnerRadio, thisRow, 4)
            
            Case 5
 
                    cboGrouping_02_Jingles_Compacting.text = ""
                    Select Case thisID
                        Case defCompactJingleGroup(1)
                            Call SelectItemDataInDBCombo(cboGrouping_02_Jingles_Compacting, 1)
                        Case defCompactJingleGroup(2)
                            Call SelectItemDataInDBCombo(cboGrouping_02_Jingles_Compacting, 2)
                        Case defCompactJingleGroup(3)
                            Call SelectItemDataInDBCombo(cboGrouping_02_Jingles_Compacting, 3)
                        Case defCompactJingleGroup(4)
                            Call SelectItemDataInDBCombo(cboGrouping_02_Jingles_Compacting, 4)
                        Case Else
                            Call SelectItemDataInDBCombo(cboGrouping_02_Jingles_Compacting, 0)
                    End Select
                    
                    Call GridEditCBO(2, flxJingleGroups, cboGrouping_02_Jingles_Compacting, thisRow, 5)
                
                
            Case Else
                Exit Sub
        End Select
    End With
    
    disableCBOChangeEvent(2) = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJingleGroups_DblClick: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxJingleGroups_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long
    
    With flxJingleGroups
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        selectedGroupID(2) = checkLongNumeric(.TextMatrix(selRow, 0))
        selectedGroupTitle(2) = .TextMatrix(selRow, 1)
    End With
        
    Call highlightThisRow(flxJingleGroups, selRow, 0, -1, 1, 1)
    Call setButton(btnGrouping_Delete(2), getAvailableElementBoolean(jingleGroupArray_CAT_DEL, thisID), btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJingleGroups_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'************************************************************************************
'***
'************************************************************************************
Private Sub flxClxGroups_DblClick()
On Error GoTo ErrorHandler
    
    Dim thisCol As Integer
    Dim thisRow As Long
    Dim thisID As Long
    
    Dim thisClxType As Long
    
    hideAddNewComponents "clx"
    disableCBOChangeEvent(3) = True
    
    With flxCLXGroups
        thisRow = .MouseRow
        thisCol = .MouseCol
        thisID = checkLongNumeric(.TextMatrix(thisRow, 0))
        If thisID = 0 Then Exit Sub
        'If getAvailableElementBoolean(clxGroupArray_CAT_MOD, thisID) = False Then Exit Sub
        
        Select Case thisCol
            Case 1
                txtGrouping_03_Clx_Set_Title.text = .TextMatrix(thisRow, 1)
                Call GridEditText(3, flxCLXGroups, txtGrouping_03_Clx_Set_Title, thisRow, 1)
            Case 4
                cboGrouping_03_Clx_Set_OwnerRadio.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_03_Clx_Set_OwnerRadio, .TextMatrix(thisRow, 3))
                Call GridEditCBO(3, flxCLXGroups, cboGrouping_03_Clx_Set_OwnerRadio, thisRow, 4)
                
            Case 6
                cboGrouping_03_Clx_Set_ClxType.text = ""
                thisClxType = getClxTypeValueLongByString(.TextMatrix(thisRow, 5))
                Call SelectItemDataInDBCombo(cboGrouping_03_Clx_Set_ClxType, thisClxType)
                Call GridEditCBO(3, flxCLXGroups, cboGrouping_03_Clx_Set_ClxType, thisRow, 6)
            
            Case 7
                txtGrouping_03_Clx_Set_RdsText.text = .TextMatrix(thisRow, 7)
                Call GridEditText(3, flxCLXGroups, txtGrouping_03_Clx_Set_RdsText, thisRow, 7)
            Case Else
                Exit Sub
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxClxGroups_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxClxGroups_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long
    
    With flxCLXGroups
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        selectedGroupID(3) = checkLongNumeric(.TextMatrix(selRow, 0))
        selectedGroupTitle(3) = .TextMatrix(selRow, 1)
    End With
        
    Call highlightThisRow(flxCLXGroups, selRow, 0, -1, 1, 1)
    Call setButton(btnGrouping_Delete(3), getAvailableElementBoolean(clxGroupArray_CAT_DEL, thisID), btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxClxGroups_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'************************************************************************************
'***
'************************************************************************************
Private Sub flxVoiceGroups_DblClick()
On Error GoTo ErrorHandler
    
    Dim thisCol As Integer
    Dim thisRow As Long
    Dim thisID As Long
    
    hideAddNewComponents "voices"
    disableCBOChangeEvent(4) = True
    
    With flxVoiceGroups
        thisRow = .MouseRow
        thisCol = .MouseCol
        thisID = checkLongNumeric(.TextMatrix(thisRow, 0))
        If thisID = 0 Then Exit Sub
        'If getAvailableElementBoolean(voiceGroupArray_CAT_MOD, thisID) = False Then Exit Sub
        
        Select Case thisCol
            Case 1
                txtGrouping_04_Voice_Set_Title.text = .TextMatrix(thisRow, 1)
                Call GridEditText(4, flxVoiceGroups, txtGrouping_04_Voice_Set_Title, thisRow, 1)
            Case 4
                cboGrouping_04_Voice_Set_OwnerRadio.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_04_Voice_Set_OwnerRadio, .TextMatrix(thisRow, 3))
                Call GridEditCBO(4, flxVoiceGroups, cboGrouping_04_Voice_Set_OwnerRadio, thisRow, 4)
            '56
            Case 8
                txtGrouping_04_Voice_Set_MinQuota.text = .TextMatrix(thisRow, 7)
                Call GridEditText(4, flxVoiceGroups, txtGrouping_04_Voice_Set_MinQuota, thisRow, 8)
            
            Case 10
                txtGrouping_04_Voice_Set_MaxQuota.text = .TextMatrix(thisRow, 9)
                Call GridEditText(4, flxVoiceGroups, txtGrouping_04_Voice_Set_MaxQuota, thisRow, 10)
                
            Case 12
                cboGrouping_04_Voice_Set_NotifyIsOn.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_04_Voice_Set_NotifyIsOn, .TextMatrix(thisRow, 11))
                Call GridEditCBO(4, flxVoiceGroups, cboGrouping_04_Voice_Set_NotifyIsOn, thisRow, 12)
            
            Case 14
                cboGrouping_04_Voice_Set_NotifyRecipientUser.text = ""
                Call SelectItemDataInDBCombo(cboGrouping_04_Voice_Set_NotifyRecipientUser, .TextMatrix(thisRow, 13))
                Call GridEditCBO(4, flxVoiceGroups, cboGrouping_04_Voice_Set_NotifyRecipientUser, thisRow, 14)
            Case Else
                Exit Sub
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxVoiceGroups_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxVoiceGroups_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long
    
    Call setButton(btnGrouping_Delete(4), getAvailableElementBoolean(voiceGroupArray_CAT_DEL, thisID), btnColorRed)
    
    With flxVoiceGroups
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        selectedGroupID(4) = checkLongNumeric(.TextMatrix(selRow, 0))
        selectedGroupTitle(4) = .TextMatrix(selRow, 1)
       
        If .TextMatrix(selRow, 15) <> "" Then
            Call setButton(btnGrouping_SendEmailNotification(4), True, &H80&)
        Else
            Call setButton(btnGrouping_SendEmailNotification(4), False, &H80&)
        End If
    End With
  
    Call highlightThisRow(flxVoiceGroups, selRow, 0, -1, 1, 1)
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxVoiceGroups_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Private Sub hideAddNewComponents(callerIS As String)
On Error GoTo ErrorHandler
    
    Select Case callerIS
        Case "songs"
            txtGrouping_00_Songs_Set_Title.Visible = False
            
            cboGrouping_00_Songs_MaxFreq.Visible = False
            cboGrouping_00_Songs_MaxFreqPerformer.Visible = False
            cboGrouping_00_Songs_HourDiff.Visible = False
            cboGrouping_00_Songs_Set_OwnerRadio.Visible = False
            
        Case "jingles"
            txtGrouping_02_Jingles_Set_Title.Visible = False
            cboGrouping_02_Jingles_Set_OwnerRadio.Visible = False
            
        Case "clx"
            txtGrouping_03_Clx_Set_Title.Visible = False
            cboGrouping_03_Clx_Set_OwnerRadio.Visible = False
            cboGrouping_03_Clx_Set_ClxType.Visible = False
            txtGrouping_03_Clx_Set_RdsText.Visible = False
            
        Case "voices"
            txtGrouping_04_Voice_Set_Title.Visible = False
            cboGrouping_04_Voice_Set_OwnerRadio.Visible = False
            txtGrouping_04_Voice_Set_MinQuota.Visible = False
            txtGrouping_04_Voice_Set_MaxQuota.Visible = False
            cboGrouping_04_Voice_Set_NotifyIsOn.Visible = False
            cboGrouping_04_Voice_Set_NotifyRecipientUser.Visible = False
            
        Case Else
            Debug.Print "unknown caller in hideAddNewComponents: " & callerIS
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "hideAddNewComponents: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub GridEditText(callerIndexIs As Integer, grid As MSHFlexGrid, txtBox As TextBox, selRow As Long, selCol As Integer)
On Error GoTo ErrorHandler

   editGridRow(callerIndexIs) = selRow
   editGridCol(callerIndexIs) = selCol

   With grid
        If selRow = 0 Then Exit Sub
        .Col = selCol
        'use correct font
        txtBox.FontName = .FontName
        txtBox.FontSize = .FontSize

        'position the edit box
        txtBox.Left = .CellLeft + .Left
        txtBox.top = .CellTop + .top
        txtBox.Height = .CellHeight
        txtBox.Width = .CellWidth
        txtBox.Visible = True
        txtBox.Locked = False
        txtBox.ZOrder 0
        txtBox.SetFocus
        txtBox.selStart = Len(txtBox.text)
        'txtBox.selStart = 1
        
        'preservedGridEditTop = txtBox.top
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GridEditText" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Sub GridEditCBO(callerIndexIs As Integer, grid As MSHFlexGrid, cbo As DataCombo, selRow As Long, selCol As Integer)
10    On Error GoTo ErrorHandler

         editGridRow(callerIndexIs) = selRow
         editGridCol(callerIndexIs) = selCol
         
         Debug.Print selRow
         
20       With grid
30            If selRow = 0 Then Exit Sub
40            .Col = selCol
              'use correct font
50            cbo.Font.name = .FontName
60            cbo.Font.Size = .FontSize

              'position the edit box
70            cbo.Left = .CellLeft + .Left
80            cbo.top = .CellTop + .top
90            cbo.Width = .CellWidth
100           cbo.Visible = True
              'cbo.Locked = False
110           cbo.ZOrder 0
              
              ' release boolean value, enable change event after it is visible
120           disableCBOChangeEvent(callerIndexIs) = False
              
130           cbo.SetFocus
140       End With

150   Exit Sub
ErrorHandler:
160       Call ErrorLogWrite("ERR", "GridEditCBO" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub GridEditMaskEdBox(callerIndexIs As Integer, grid As MSHFlexGrid, txtBox As MaskEdBox, selRow As Long, selCol As Integer)
On Error GoTo ErrorHandler

   editGridRow(callerIndexIs) = selRow
   editGridCol(callerIndexIs) = selCol

   With grid
        If selRow = 0 Then Exit Sub
        .Col = selCol
        'use correct font
        txtBox.Font.name = .FontName
        txtBox.Font.Size = .FontSize

        'position the edit box
        txtBox.Left = .CellLeft + .Left
        txtBox.top = .CellTop + .top
        txtBox.Height = .CellHeight
        txtBox.Width = .CellWidth
        txtBox.Visible = True
        'txtBox.Locked = False
        txtBox.ZOrder 0
        txtBox.SetFocus
        txtBox.selStart = Len(txtBox.text)
        'txtBox.selStart = 1
        
        'preservedGridEditTop = txtBox.top
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GridEditText" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub









Private Sub tmrTrashAdmin_Timer()
On Error GoTo ErrorHandler

    
    If defDebugmode = 1 Then
        frm42MetaData.lblMetaDataCreatedUpdated(1).Caption = m_trash_booKeyCtrl(4) & " " & m_trash_booKeyShift(4)
    End If


Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "tmrTrashAdmin_Timer" & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrorHandler

    tmrTrashAdmin.Enabled = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_Unload" & Err.Number & "  " & Err.Description)
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*** songs
'******************************************************************************************************
'******************************************************************************************************
Private Sub txtGrouping_00_Songs_Set_Title_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_00_Songs_Set_Title.text)
        newText = setDatabaseTextFieldNews(newText, 58)
        flxSongCategory.TextMatrix(editGridRow(0), editGridCol(0)) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defMetaDataForeignKeyTable_Title & " = '" & newText & "' WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        txtGrouping_00_Songs_Set_Title.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 0, True
        
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_00_Songs_Set_Title.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_02_Jingles_Set_Title_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub txtGrouping_00_Songs_Set_ShortTitle_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_00_Songs_Set_ShortTitle.text)
        newText = setDatabaseTextFieldNews(newText, 4)
        flxSongCategory.TextMatrix(editGridRow(0), editGridCol(0)) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryShortTitle & " = '" & newText & "' WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        txtGrouping_00_Songs_Set_ShortTitle.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 0, True
        
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_00_Songs_Set_ShortTitle.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_00_Songs_Set_ShortTitle_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

'''Itt kell módosítani a MaxFreq-et!
Private Sub txtGrouping_00_Songs_MaxFreq_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_00_Songs_MaxFreq.text)
        flxSongCategory.TextMatrix(editGridRow(0), editGridCol(0)) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryMaxFreq & " = " & GetTimeInSeconds(newText) & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        txtGrouping_00_Songs_MaxFreq.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 0, True
        
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_00_Songs_MaxFreq.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_00_Songs_MaxFreq_KeyPress" & Err.Number & "  " & Err.Description)
End Sub


Private Sub cboGrouping_00_Songs_MaxFreq_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case 27
            cboGrouping_00_Songs_MaxFreq.Visible = False
        Case 13
            Call cboGrouping_00_Songs_MaxFreq_Change
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_MaxFreq_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_MaxFreq_Change()
On Error GoTo ErrorHandler

    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String

    ' do not act if new values added
    If disableCBOChangeEvent(0) = True Then Exit Sub

    newID = getDataCBO_ID(cboGrouping_00_Songs_MaxFreq)

    With cboGrouping_00_Songs_MaxFreq
        newText = .text
        flxSongCategory.TextMatrix(editGridRow(0), 7) = newID
        flxSongCategory.TextMatrix(editGridRow(0), 8) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryMaxFreq & " = " & newID & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        .Visible = False

        'updateVoiceGroupArraysOnChange
        'Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_MaxFreq_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub txtGrouping_00_Songs_MaxFreqPerformer_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_00_Songs_MaxFreqPerformer.text)
        flxSongCategory.TextMatrix(editGridRow(0), editGridCol(0)) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryMaxFreqPerformer & " = " & GetTimeInSeconds(newText) & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        txtGrouping_00_Songs_MaxFreqPerformer.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 0, True
        
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_00_Songs_MaxFreqPerformer.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_00_Songs_MaxFreqPerformer_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_MaxFreqPerformer_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case 27
            cboGrouping_00_Songs_MaxFreqPerformer.Visible = False
        Case 13
            Call cboGrouping_00_Songs_MaxFreqPerformer_Change
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_MaxFreqPerformer_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_MaxFreqPerformer_Change()
On Error GoTo ErrorHandler

    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String

    ' do not act if new values added
    If disableCBOChangeEvent(0) = True Then Exit Sub

    newID = getDataCBO_ID(cboGrouping_00_Songs_MaxFreqPerformer)

    With cboGrouping_00_Songs_MaxFreqPerformer
        newText = .text
        flxSongCategory.TextMatrix(editGridRow(0), 9) = newID
        flxSongCategory.TextMatrix(editGridRow(0), 10) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryMaxFreqPerformer & " = " & newID & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        .Visible = False

        'updateVoiceGroupArraysOnChange
        'Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_MaxFreqPerformer_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub txtGrouping_00_Songs_HourDiff_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_00_Songs_HourDiff.text)
        flxSongCategory.TextMatrix(editGridRow(0), editGridCol(0)) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryHourDifference & " = " & GetTimeInSeconds(newText) & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        txtGrouping_00_Songs_HourDiff.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 0, True
        
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_00_Songs_HourDiff.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_00_Songs_MaxFreqPerformer_KeyPress" & Err.Number & "  " & Err.Description)
End Sub


Private Sub cboGrouping_00_Songs_HourDiff_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case 27
            cboGrouping_00_Songs_HourDiff.Visible = False
        Case 13
            Call cboGrouping_00_Songs_HourDiff_Change
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_MaxFreqPerformer_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_HourDiff_Change()
On Error GoTo ErrorHandler

    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String

    ' do not act if new values added
    If disableCBOChangeEvent(0) = True Then Exit Sub

    newID = getDataCBO_ID(cboGrouping_00_Songs_HourDiff)

    With cboGrouping_00_Songs_HourDiff
        newText = .text
        flxSongCategory.TextMatrix(editGridRow(0), 11) = newID
        flxSongCategory.TextMatrix(editGridRow(0), 12) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryHourDifference & " = " & newID & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        .Visible = False

        'updateVoiceGroupArraysOnChange
        'Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_HourDiff_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_EnableShortInfo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_00_Songs_EnableShortInfo.Visible = False
        Case 13
            Call cboGrouping_00_Songs_EnableShortInfo_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_EnableShortInfo_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_EnableShortInfo_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent(0) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_00_Songs_EnableShortInfo)
    
    With cboGrouping_00_Songs_EnableShortInfo
        newText = .text
        flxSongCategory.TextMatrix(editGridRow(0), 5) = newID
        flxSongCategory.TextMatrix(editGridRow(0), 6) = newText
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defSongCategoryElse02 & " = " & newID & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        .Visible = False
        
        'updateVoiceGroupArraysOnChange
        'Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_EnableShortInfo_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_Set_OwnerRadio_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_00_Songs_Set_OwnerRadio.Visible = False
        Case 13
            Call cboGrouping_00_Songs_Set_OwnerRadio_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_Set_OwnerRadio_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_Set_OwnerRadio_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent(0) = True Then Exit Sub
    
    'MsgBox ""
    
    newID = getDataCBO_ID(cboGrouping_00_Songs_Set_OwnerRadio)
    'If newID = CLng(groupingRadioIs(2)) Then Exit Sub
    
    With cboGrouping_00_Songs_Set_OwnerRadio
        newText = .text
        flxSongCategory.TextMatrix(editGridRow(0), 13) = newID
        flxSongCategory.TextMatrix(editGridRow(0), 14) = newText
        .Visible = False
        
        targetQuery = "UPDATE " & defTblMetaDataSongCategory & " SET " & defMetaDataForeignKeyTable_RadioID & " = " & newID & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & flxSongCategory.TextMatrix(editGridRow(0), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 0, True
        setFormBackAsActual frm42MetaData
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_Set_OwnerRadio_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_Compacting_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    Dim groupID As Long
    Dim i As Integer
    
    ' do not act if new values added
    If disableCBOChangeEvent(0) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_00_Songs_Compacting)
    
    With cboGrouping_00_Songs_Compacting
        groupID = checkLongNumeric(Me.flxSongCategory.TextMatrix(editGridRow(0), 0))
        
        ' first clear
        For i = 1 To 4
            If defCompactSongGroup(i) = groupID Then
                defCompactSongGroup(i) = 0
                Call sWriteINI2("Compacting", "SongGroup" & i, str(0), defCommonSettingsSelector)
            End If
        Next i
                
        If newID > 0 Then
            defCompactSongGroup(newID) = groupID
            Call sWriteINI2("Compacting", "SongGroup" & newID, str(groupID), defCommonSettingsSelector)
        End If
        
        Call formatSongCategory_Grouping(flxSongCategory)
        
        .Visible = False
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_Compacting_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_00_Songs_Compacting_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_00_Songs_Compacting.Visible = False
        Case 13
            Call cboGrouping_00_Songs_Compacting_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_00_Songs_Compacting_KeyDown" & Err.Number & "  " & Err.Description)
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*** jingles
'******************************************************************************************************
'******************************************************************************************************
Private Sub txtGrouping_02_Jingles_Set_Title_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_02_Jingles_Set_Title.text)
        newText = setDatabaseTextFieldNews(newText, 58)
        flxJingleGroups.TextMatrix(editGridRow(2), editGridCol(2)) = newText
        targetQuery = "UPDATE " & defTblSignalGroups & " SET " & defSignalGroupsTitle & " = '" & newText & "' WHERE " & defSignalGroupsID & " = " & flxJingleGroups.TextMatrix(editGridRow(2), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        txtGrouping_02_Jingles_Set_Title.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 2, True
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_02_Jingles_Set_Title.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_02_Jingles_Set_Title_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_02_Jingles_Set_OwnerRadio_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_02_Jingles_Set_OwnerRadio.Visible = False
        Case 13
            Call cboGrouping_02_Jingles_Set_OwnerRadio_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_02_Jingles_Set_OwnerRadio_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_02_Jingles_Set_OwnerRadio_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent(2) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_02_Jingles_Set_OwnerRadio)
    'If newID = CLng(groupingRadioIs(2)) Then Exit Sub
    
    With cboGrouping_02_Jingles_Set_OwnerRadio
        newText = .text
        flxJingleGroups.TextMatrix(editGridRow(2), 3) = newID
        flxJingleGroups.TextMatrix(editGridRow(2), 4) = newText
        targetQuery = "UPDATE " & defTblSignalGroups & " SET " & defSignalGroupsOwnRadio & " = " & newID & " WHERE " & defSignalGroupsID & " = " & flxJingleGroups.TextMatrix(editGridRow(2), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        .Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 2, True
        setFormBackAsActual frm42MetaData
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_02_Jingles_Set_OwnerRadio_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_02_Jingles_Compacting_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    Dim groupID As Long
    Dim i As Integer
    
    ' do not act if new values added
    If disableCBOChangeEvent(2) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_02_Jingles_Compacting)
    
    With cboGrouping_02_Jingles_Compacting
        groupID = checkLongNumeric(flxJingleGroups.TextMatrix(editGridRow(2), 0))
        
        ' first clear
        For i = 1 To 4
            If defCompactJingleGroup(i) = groupID Then
                defCompactJingleGroup(i) = 0
                Call sWriteINI2("Compacting", "Group" & i, str(0), defCommonSettingsSelector)
            End If
        Next i
                
        If newID > 0 Then
            defCompactJingleGroup(newID) = groupID
            Call sWriteINI2("Compacting", "Group" & newID, str(defCompactJingleGroup(newID)), defCommonSettingsSelector)
        End If
        
        Call formatJingleGroup_Grouping(flxJingleGroups)
        
        .Visible = False
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_02_Jingles_Compacting_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_02_Jingles_Compacting_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_02_Jingles_Compacting.Visible = False
        Case 13
            Call cboGrouping_02_Jingles_Compacting_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_02_Jingles_Compacting_KeyDown" & Err.Number & "  " & Err.Description)
End Sub
'******************************************************************************************************
'******************************************************************************************************
'*** clx
'******************************************************************************************************
'******************************************************************************************************
Private Sub txtGrouping_03_Clx_Set_Title_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_03_Clx_Set_Title.text)
        newText = setDatabaseTextFieldNews(newText, 58)
        flxCLXGroups.TextMatrix(editGridRow(3), editGridCol(3)) = newText
        targetQuery = "UPDATE " & defTblCLXGroups & " SET " & defCLXGroupsTitle & " = '" & newText & "' WHERE " & defCLXGroupsID & " = " & flxCLXGroups.TextMatrix(editGridRow(3), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        txtGrouping_03_Clx_Set_Title.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 3, True
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_03_Clx_Set_Title.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_03_Clx_Set_Title_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_03_Clx_Set_OwnerRadio_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_03_Clx_Set_OwnerRadio.Visible = False
        Case 13
            Call cboGrouping_03_Clx_Set_OwnerRadio_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_03_Clx_Set_OwnerRadio_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_03_Clx_Set_OwnerRadio_Change()
10    On Error GoTo ErrorHandler
          
          Dim newID As Long
          Dim newText As String
          Dim targetQuery As String
          
          ' do not act if new values added
20        If disableCBOChangeEvent(3) = True Then Exit Sub
          
30        newID = getDataCBO_ID(cboGrouping_03_Clx_Set_OwnerRadio)
          
40        With cboGrouping_03_Clx_Set_OwnerRadio
50            newText = .text
60            flxCLXGroups.TextMatrix(editGridRow(3), 3) = newID
70            flxCLXGroups.TextMatrix(editGridRow(3), 4) = newText
80            targetQuery = "UPDATE " & defTblCLXGroups & " SET " & defCLXGroupsOwnRadio & " = " & newID & " WHERE " & defCLXGroupsID & " = " & flxCLXGroups.TextMatrix(editGridRow(3), 0)
90            If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
              .Visible = False
              
100           Call WriteDatabaseUpdated("uac")
              Refresh_Categories 3, True
              setFormBackAsActual frm42MetaData
110       End With

120   Exit Sub
ErrorHandler:
130       Call ErrorLogWrite("ERR", "cboGrouping_03_Clx_Set_OwnerRadio_Change" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub cboGrouping_03_Clx_Set_ClxType_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_03_Clx_Set_ClxType.Visible = False
        Case 13
            Call cboGrouping_03_Clx_Set_ClxType_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_03_Clx_Set_OwnerRadio_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_03_Clx_Set_ClxType_Change()
10    On Error GoTo ErrorHandler
          
          Dim newID As Long
          Dim newIDString As String ' -, news, commertials
          Dim newText As String
          Dim targetQuery As String
          
          ' do not act if new values added
20        If disableCBOChangeEvent(3) = True Then Exit Sub
          
30        newID = getDataCBO_ID(cboGrouping_03_Clx_Set_ClxType)
          newIDString = setClxTypeValueStringByLong(newID)
          
40        With cboGrouping_03_Clx_Set_ClxType
50            newText = .text
60            flxCLXGroups.TextMatrix(editGridRow(3), 5) = newIDString
70            flxCLXGroups.TextMatrix(editGridRow(3), 6) = newText
80            targetQuery = "UPDATE " & defTblCLXGroups & " SET " & defCLXGroupsPicture & " = '" & newIDString & "' WHERE " & defCLXGroupsID & " = " & flxCLXGroups.TextMatrix(editGridRow(3), 0)
90            If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
              .Visible = False
              
              Call WriteDatabaseUpdated("uac")
110       End With

120   Exit Sub
ErrorHandler:
130       Call ErrorLogWrite("ERR", "cboGrouping_03_Clx_Set_OwnerRadio_Change" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub txtGrouping_03_Clx_Set_RdsText_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_03_Clx_Set_RdsText.text)
        newText = setDatabaseTextFieldNews(newText, 100)
        flxCLXGroups.TextMatrix(editGridRow(3), editGridCol(3)) = newText
        targetQuery = "UPDATE " & defTblCLXGroups & " SET " & defCLXGroupsRdsText & " = '" & newText & "' WHERE " & defCLXGroupsID & " = " & flxCLXGroups.TextMatrix(editGridRow(3), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        txtGrouping_03_Clx_Set_RdsText.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_03_Clx_Set_RdsText.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_03_Clx_Set_RdsText_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*** voice
'******************************************************************************************************
'******************************************************************************************************
Private Sub txtGrouping_04_Voice_Set_Title_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtGrouping_04_Voice_Set_Title.text)
        newText = setDatabaseTextFieldNews(newText, 58)
        flxVoiceGroups.TextMatrix(editGridRow(4), editGridCol(4)) = newText
        targetQuery = "UPDATE " & defTblVoiceGroups & " SET " & defVoiceGroupsTitle & " = '" & newText & "' WHERE " & defVoiceGroupsID & " = " & flxVoiceGroups.TextMatrix(editGridRow(4), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        updateVoiceGroupArraysOnChange
        txtGrouping_04_Voice_Set_Title.Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 4, True
        setFormBackAsActual frm42MetaData
        
    ElseIf KeyAscii = 27 Then
        txtGrouping_04_Voice_Set_Title.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_04_Voice_Set_Title_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_04_Voice_Set_OwnerRadio_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_04_Voice_Set_OwnerRadio.Visible = False
        Case 13
            Call cboGrouping_04_Voice_Set_OwnerRadio_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voice_Set_OwnerRadio_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_04_Voice_Set_OwnerRadio_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent(4) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_04_Voice_Set_OwnerRadio)
    'If newID = CLng(groupingRadioIs(2)) Then Exit Sub
    
    With cboGrouping_04_Voice_Set_OwnerRadio
        newText = .text
        flxVoiceGroups.TextMatrix(editGridRow(4), 3) = newID
        flxVoiceGroups.TextMatrix(editGridRow(4), 4) = newText
        targetQuery = "UPDATE " & defTblVoiceGroups & " SET " & defVoiceGroupsOwnRadio & " = " & newID & " WHERE " & defVoiceGroupsID & " = " & flxVoiceGroups.TextMatrix(editGridRow(4), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        .Visible = False
        
        Call WriteDatabaseUpdated("uac")
        Refresh_Categories 4, True
        setFormBackAsActual frm42MetaData
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voice_Set_OwnerRadio_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub txtGrouping_04_Voice_Set_MinQuota_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newNumber = checkNumeric(txtGrouping_04_Voice_Set_MinQuota.text)
        flxVoiceGroups.TextMatrix(editGridRow(4), 7) = newNumber
        flxVoiceGroups.TextMatrix(editGridRow(4), 8) = newNumber & " perc"
        targetQuery = "UPDATE " & defTblVoiceGroups & " SET " & defVoiceGroupsMinQuota & " = " & newNumber & " WHERE " & defVoiceGroupsID & " = " & flxVoiceGroups.TextMatrix(editGridRow(4), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        txtGrouping_04_Voice_Set_MinQuota.Visible = False
        
        updateVoiceGroupArraysOnChange
        Call WriteDatabaseUpdated("uac")
    ElseIf KeyAscii = 27 Then
        txtGrouping_04_Voice_Set_MinQuota.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_04_Voice_Set_MinQuota_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub txtGrouping_04_Voice_Set_MaxQuota_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        newNumber = checkNumeric(txtGrouping_04_Voice_Set_MaxQuota.text)
        flxVoiceGroups.TextMatrix(editGridRow(4), 9) = newNumber
        flxVoiceGroups.TextMatrix(editGridRow(4), 10) = newNumber & " perc"
        targetQuery = "UPDATE " & defTblVoiceGroups & " SET " & defVoiceGroupsMaxQuota & " = " & newNumber & " WHERE " & defVoiceGroupsID & " = " & flxVoiceGroups.TextMatrix(editGridRow(4), 0)
      
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        txtGrouping_04_Voice_Set_MaxQuota.Visible = False
        
        updateVoiceGroupArraysOnChange
        Call WriteDatabaseUpdated("uac")
    ElseIf KeyAscii = 27 Then
        txtGrouping_04_Voice_Set_MaxQuota.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtGrouping_04_Voice_Set_MaxQuota_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_04_Voice_Set_NotifyIsOn_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_04_Voice_Set_NotifyIsOn.Visible = False
        Case 13
            Call cboGrouping_04_Voice_Set_NotifyIsOn_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voice_Set_NotifyIsOn_KeyPress" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_04_Voice_Set_NotifyIsOn_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent(4) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_04_Voice_Set_NotifyIsOn)
    'If newID = CLng(groupingRadioIs(2)) Then Exit Sub
    
    With cboGrouping_04_Voice_Set_NotifyIsOn
        newText = .text
        flxVoiceGroups.TextMatrix(editGridRow(4), 11) = newID
        flxVoiceGroups.TextMatrix(editGridRow(4), 12) = newText
        targetQuery = "UPDATE " & defTblVoiceGroups & " SET " & defVoiceGroupsNotifyIsOn & " = " & newID & " WHERE " & defVoiceGroupsID & " = " & flxVoiceGroups.TextMatrix(editGridRow(4), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        .Visible = False
        
        updateVoiceGroupArraysOnChange
        Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voice_Set_NotifyIsOn_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_04_Voice_Set_NotifyRecipientUser_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboGrouping_04_Voice_Set_NotifyRecipientUser.Visible = False
        Case 13
            Call cboGrouping_04_Voice_Set_NotifyRecipientUser_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voice_Set_NotifyRecipientUser_KeyDown" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboGrouping_04_Voice_Set_NotifyRecipientUser_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent(4) = True Then Exit Sub
    
    newID = getDataCBO_ID(cboGrouping_04_Voice_Set_NotifyRecipientUser)
    'If newID = CLng(groupingRadioIs(2)) Then Exit Sub
    
    With cboGrouping_04_Voice_Set_NotifyRecipientUser
        newText = .text
        flxVoiceGroups.TextMatrix(editGridRow(4), 13) = newID
        flxVoiceGroups.TextMatrix(editGridRow(4), 14) = newText
        targetQuery = "UPDATE " & defTblVoiceGroups & " SET " & defVoiceGroupsNotifyRecipientUser & " = " & newID & " WHERE " & defVoiceGroupsID & " = " & flxVoiceGroups.TextMatrix(editGridRow(4), 0)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("structure", targetQuery)
        .Visible = False
        
        updateVoiceGroupArraysOnChange
        Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboGrouping_04_Voice_Set_NotifyRecipientUser_Change" & Err.Number & "  " & Err.Description)
End Sub

'******************************************************************************************************
'******************************************************************************************************
'*** common
'******************************************************************************************************
'******************************************************************************************************

Public Sub openMetaDataGroupByFlag()
On Error GoTo ErrorHandler
    
    ' grouping
    pctGrouping(0).Visible = False
    
    pctGrouping(2).Visible = False
    pctGrouping(3).Visible = False
    pctGrouping(4).Visible = False
    pctGrouping(5).Visible = False
    
    ' trash management
    pctTrash(0).Visible = False
    pctTrash(2).Visible = False
    pctTrash(3).Visible = False
    pctTrash(4).Visible = False
    
    
    
    Select Case metaDataFlagIs
        Case "D"
            ' 00_songs
            hideAddNewComponents "songs"
            
            fillDataCombo_Structure_OwnerRadio cboGrouping_00_Songs_OwnerRadio
            SelectItemDataInDBCombo cboGrouping_00_Songs_OwnerRadio, 0
            
            fillDataCombo_Structure_YesNo cboGrouping_00_Songs_EnableShortInfo
            
            
            fillDataCombo_Songs_MaxFreq cboGrouping_00_Songs_MaxFreq
            fillDataCombo_Songs_MaxFreqPerformer cboGrouping_00_Songs_MaxFreqPerformer
            fillDataCombo_Songs_HourDiff cboGrouping_00_Songs_HourDiff
            
            fillDataCombo_Structure_OwnerRadio cboGrouping_00_Songs_Set_OwnerRadio
            
            fillDataCombo_CompactingGroups cboGrouping_00_Songs_Compacting
            
            pctGrouping(0).Visible = True
            Call setButton(btnGrouping_Delete(0), False, btnColorRed)
            
        Case "S"
            ' 02_jingles
            hideAddNewComponents "jingles"
            
            fillDataCombo_Structure_OwnerRadio cboGrouping_02_Jingles_OwnerRadio
            SelectItemDataInDBCombo cboGrouping_02_Jingles_OwnerRadio, 0
            
            fillDataCombo_Structure_OwnerRadio cboGrouping_02_Jingles_Set_OwnerRadio
            
            fillDataCombo_CompactingGroups cboGrouping_02_Jingles_Compacting
            
            pctGrouping(2).Visible = True
            Call setButton(btnGrouping_Delete(2), False, btnColorRed)
            
        Case "C"
             '03_clx
             hideAddNewComponents "clx"
             
             fillDataCombo_Structure_OwnerRadio cboGrouping_03_Clx_OwnerRadio
             SelectItemDataInDBCombo cboGrouping_03_Clx_OwnerRadio, 0
             
             fillDataCombo_Structure_OwnerRadio cboGrouping_03_Clx_Set_OwnerRadio
             fillDataCombo_Structure_ClxType cboGrouping_03_Clx_Set_ClxType
             
             
            pctGrouping(3).Visible = True
            Call setButton(btnGrouping_Delete(3), False, btnColorRed)
            
        Case "V"
            ' 04_voices
            hideAddNewComponents "voices"
            
            fillDataCombo_Structure_OwnerRadio cboGrouping_04_Voices_OwnerRadio
            SelectItemDataInDBCombo cboGrouping_04_Voices_OwnerRadio, 0
            
            fillDataCombo_Structure_OwnerRadio cboGrouping_04_Voice_Set_OwnerRadio
            fillDataCombo_Structure_YesNo cboGrouping_04_Voice_Set_NotifyIsOn
            fillDataCombo_Structure_Users cboGrouping_04_Voice_Set_NotifyRecipientUser ', "SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"

            pctGrouping(4).Visible = True
            Call setButton(btnGrouping_Delete(4), False, btnColorRed)
            Call setButton(btnGrouping_SendEmailNotification(4), False, &H80&)
            
        Case "N"
            ' 05_news
            fillDataCombo_Structure_OwnerRadio cboGrouping_05_News_OwnerRadio
            
            pctGrouping(5).Visible = True
            
        Case Else
            Debug.Print "openMetaDataGroupByFlag wrong caller: " & metaDataFlagIs
            
    End Select
    
    Select Case metaDataFlagIs
        Case "D", "S", "C", "V"
            Call DataGetMetaDataGroups
    End Select
    
    resizeGroupingElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openMetaDataGroupByFlag: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub openMetaDataTrashByFlag()
On Error GoTo ErrorHandler
    
    ' grouping
    pctGrouping(0).Visible = False
    pctGrouping(2).Visible = False
    pctGrouping(3).Visible = False
    pctGrouping(4).Visible = False
    pctGrouping(5).Visible = False
    
    ' trash management
    pctTrash(0).Visible = False
    pctTrash(2).Visible = False
    pctTrash(3).Visible = False
    pctTrash(4).Visible = False
    
    Select Case metaDataFlagIs
        Case "D"
            fillDataCombo_Structure_OwnerRadio cboTrash_00_songs_OwnerRadio
            SelectItemDataInDBCombo cboTrash_00_songs_OwnerRadio, 0
            
            pctTrash(0).Visible = True
            Call setButton(btnTrash_Restore(0), False, &HC000&)
            Call setButton(btnTrash_Delete(0), False, &HFF&)
        Case "S"
            fillDataCombo_Structure_OwnerRadio cboTrash_02_Jingles_OwnerRadio
            SelectItemDataInDBCombo cboTrash_02_Jingles_OwnerRadio, 0
            
            pctTrash(2).Visible = True
            Call setButton(btnTrash_Restore(2), False, &HC000&)
            Call setButton(btnTrash_Delete(2), False, &HFF&)
        Case "C"
            fillDataCombo_Structure_OwnerRadio cboTrash_03_Clx_OwnerRadio
            SelectItemDataInDBCombo cboTrash_03_Clx_OwnerRadio, 0
            
            pctTrash(3).Visible = True
            Call setButton(btnTrash_Restore(3), False, &HC000&)
            Call setButton(btnTrash_Delete(3), False, &HFF&)
            
            
        Case "V"
            fillDataCombo_Structure_OwnerRadio cboTrash_04_Voices_OwnerRadio
            SelectItemDataInDBCombo cboTrash_04_Voices_OwnerRadio, 0
            
            pctTrash(4).Visible = True
            Call setButton(btnTrash_Restore(4), False, &HC000&)
            Call setButton(btnTrash_Delete(4), False, &HFF&)
            
        Case "N"
        
        Case Else
            Debug.Print "openMetaDataTrashByFlag wrong caller: " & metaDataFlagIs
    End Select
    
    Select Case metaDataFlagIs
        Case "D", "S", "C", "V"
            Call DataGetMetaDataTrash
    End Select
    
    resizeGroupingElements
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openMetaDataTrashByFlag: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub DataGetMetaDataGroups()
10    On Error GoTo ErrorHandler
          
          Dim query As String
          
20        Select Case metaDataFlagIs
              Case "D"
30                Call setButton(btnGrouping_Delete(0), False, btnColorRed)
40                initThisGridButSimple flxSongCategory
50                Call setFlexRecordset_Main("songcategory", songCategoryQuery_Grouping(chkGrouping_ShowOnlyOwnRadio(0).value), flxSongCategory)
60                Call formatSongCategory_Grouping(flxSongCategory)
65                Call setCheckBoxValue(chkGrouping_CompactingSongs, defCompactSongsEnabled)

70                flxSongCategory.Redraw = True
                  
80            Case "S"
90                Call setButton(btnGrouping_Delete(2), False, btnColorRed)
100               initThisGridButSimple flxJingleGroups
110               Call setFlexRecordset_Structures("jinglegroups", jingleGroupQuery_Grouping(chkGrouping_ShowOnlyOwnRadio(2).value), flxJingleGroups)
120               Call formatJingleGroup_Grouping(flxJingleGroups)
130               Call setCheckBoxValue(chkGrouping_Compacting, defCompactJinglesEnabled)
                  
140               flxJingleGroups.Redraw = True
              
150           Case "C"
160               Call setButton(btnGrouping_Delete(3), False, btnColorRed)
170               initThisGridButSimple flxCLXGroups
180               Call setFlexRecordset_Structures("clxgroups", clxGroupQuery_Grouping(chkGrouping_ShowOnlyOwnRadio(3).value), flxCLXGroups)
190               Call formatClxGroup_Grouping(flxCLXGroups)
200               flxCLXGroups.Redraw = True
              
210           Case "V"
220               Call setButton(btnGrouping_Delete(4), False, btnColorRed)
230               initThisGridButSimple flxVoiceGroups
240               Call setFlexRecordset_Structures("voicegroups", voiceGroupQuery_Grouping(chkGrouping_ShowOnlyOwnRadio(4).value), flxVoiceGroups)
250               countVoicesAndCreateArray
260               Call formatVoiceGroup_Grouping(flxVoiceGroups)
270               flxVoiceGroups.Redraw = True
280       End Select
          
ExitFromSub:
290       Exit Sub
ErrorHandler:
300       Call ErrorLogWrite("ERR", "DataGetMetaDataGroups: " & Err.Number & "  " & Err.Description & " " & Erl)
310       Resume ExitFromSub
End Sub

Public Sub DataGetMetaDataTrash()
On Error GoTo ErrorHandler
    
    Dim query As String
    
    Select Case metaDataFlagIs
        Case "D"
            m_trash_booKeyCtrl(0) = False
            m_trash_booKeyShift(0) = False
            
            Call setButton(btnTrash_Restore(0), False, &HC000&)
            Call setButton(btnTrash_Delete(0), False, &HFF&)
            
            initThisGridButSimple flxSongsTrash
            Call setFlexRecordset_Main("songtrash", songQueryTrash("", 0, 0, 0, chkTrash_ShowOnlyOwnRadio(0).value), flxSongsTrash)
            Call formatSongsTrash_Grouping(flxSongsTrash)
            flxSongsTrash.Redraw = True
            
        Case "S"
            m_trash_booKeyCtrl(2) = False
            m_trash_booKeyShift(2) = False
            
            Call setButton(btnTrash_Restore(2), False, &HC000&)
            Call setButton(btnTrash_Delete(2), False, &HFF&)
            
            initThisGridButSimple flxJinglesTrash
            Call setFlexRecordset_Main("jingletrash", jingleQueryTrash("", 0, 0, 0, chkTrash_ShowOnlyOwnRadio(2).value), flxJinglesTrash)
            Call formatJinglesTrash_Grouping(flxJinglesTrash)
            flxJinglesTrash.Redraw = True
            
        Case "C"
            m_trash_booKeyCtrl(3) = False
            m_trash_booKeyShift(3) = False
            
            Call setButton(btnTrash_Restore(3), False, &HC000&)
            Call setButton(btnTrash_Delete(3), False, &HFF&)
            
            initThisGridButSimple flxClxTrash
            Call setFlexRecordset_Structures("clxtrash", clxQueryTrash("", 0, 0, 0, chkTrash_ShowOnlyOwnRadio(3).value), flxClxTrash)
            Call formatclxTrash_Grouping(flxClxTrash)
            flxClxTrash.Redraw = True
            
        
        Case "V"
            m_trash_booKeyCtrl(4) = False
            m_trash_booKeyShift(4) = False
            
            Call setButton(btnTrash_Restore(4), False, &HC000&)
            Call setButton(btnTrash_Delete(4), False, &HFF&)

            initThisGridButSimple flxVoiceTrash
            Call setFlexRecordset_Main("voicetrash", voiceQueryTrash("", 0, 0, 0, chkTrash_ShowOnlyOwnRadio(4).value), flxVoiceTrash)
            Call formatVoicesTrash_Grouping(flxVoiceTrash)
            flxVoiceTrash.Redraw = True
            
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetMetaDataTrash: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Private Sub initThisGridButSimple(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    With grid
        .Clear
        .Rows = 2
        .Cols = 10
        .Refresh
    End With
     
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initThisGridButSimple: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

'***************************************************************************************
'***************************************************************************************
'***************************************************************************************
'*** trash management
'***************************************************************************************
'***************************************************************************************
'***************************************************************************************

Private Sub cboTrash_00_Songs_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboTrash_00_songs_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboTrash_00_songs_OwnerRadio))
    
    trashManagementRadioIs(0) = ID
    DataGetMetaDataTrash

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboTrash_00_Songs_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub cboTrash_02_Jingles_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboTrash_02_Jingles_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboTrash_02_Jingles_OwnerRadio))
    
    trashManagementRadioIs(2) = ID
    DataGetMetaDataTrash

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboTrash_02_Jingles_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

'Private Sub cboTrash_03_Clx_OwnerRadio_Click(Area As Integer)
'On Error GoTo ErrorHandler
'
'    Dim ID As Long
'
'    If Area = 0 Then Exit Sub
'
'    If cboTrash_03_Clx_OwnerRadio.Locked = True Then Exit Sub
'
'    ID = checkLongNumeric(getDataCBO_ID(cboTrash_03_Clx_OwnerRadio))
'
'    trashManagementRadioIs(3) = ID
'    DataGetMetaDataTrash
'
'ErrorExiting:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "cboTrash_03_Clx_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
'    Resume ErrorExiting
'End Sub

Private Sub cboTrash_04_Voices_OwnerRadio_Click(Area As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    If Area = 0 Then Exit Sub
    
    If cboTrash_04_Voices_OwnerRadio.Locked = True Then Exit Sub
    
    ID = checkLongNumeric(getDataCBO_ID(cboTrash_04_Voices_OwnerRadio))
    
    trashManagementRadioIs(4) = ID
    DataGetMetaDataTrash

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboTrash_04_Voices_OwnerRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub chkTrash_ShowOnlyOwnRadio_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    DataGetMetaDataTrash
    
ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkTrash_ShowOnlyOwnRadio_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub flxSongsTrash_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long ' only check is valid row or empty
    
    With flxSongsTrash
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        If Button = 1 Then
            Dim prevRow As Long
            
            trashDataID = checkLongNumeric(.TextMatrix(selRow, 0))
            trashDataTitle = .TextMatrix(selRow, 2)
            
            If m_trash_booKeyCtrl(0) = True Then
                selectTrashItem(0) = .RowSel
                
                If .TextMatrix(.RowSel, 13) <> "X" Then
                    .TextMatrix(.RowSel, 13) = "X"
                Else
                    .TextMatrix(.RowSel, 13) = ""
                End If
            End If
        
            If m_trash_booKeyShift(0) = True Then
                selectTrashItemFrom(0) = sTrashRowSong
                selectTrashItemTo(0) = .RowSel
                markTheseBrowserItems_Voices flxSongsTrash, selectTrashItemFrom(0), selectTrashItemTo(0), 13
            End If
            
            prevRow = sTrashRowSong
            sTrashRowSong = flxSongsTrash.RowSel
            
            Call highlightThisTrashRow(flxSongsTrash, sTrashRowSong, 0, -1, 1, 1, 13)
        End If
    End With
        
    If defAdoMode = "mssql" Then Call setButton(btnTrash_Restore(0), True, &HC000&)
    Call setButton(btnTrash_Delete(0), True, btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSongsTrash_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxSongsTrash_Click()
On Error GoTo ErrorHandler
    
    With flxSongsTrash
        If .MouseRow = 0 Then Exit Sub
        If .TextMatrix(0, 0) = "" Then Exit Sub
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSongsTrash_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxSongsTrash_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(0) = True
        Case vbKeyShift
            m_trash_booKeyShift(0) = True
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSongsTrash_KeyDown: " & Err.Number & " " & Erl)
End Sub

Private Sub flxSongsTrash_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(0) = False
        Case vbKeyShift
            m_trash_booKeyShift(0) = False
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxSongsTrash_KeyUp: " & Err.Number & " " & Erl)
End Sub

Private Sub flxJinglesTrash_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long ' only check is valid row or empty
    
    With flxJinglesTrash
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        If Button = 1 Then
            Dim prevRow As Long
            
            trashDataID = checkLongNumeric(.TextMatrix(selRow, 0))
            trashDataTitle = .TextMatrix(selRow, 2)
            
            If m_trash_booKeyCtrl(2) = True Then
                selectTrashItem(2) = .RowSel
                
                If .TextMatrix(.RowSel, 13) <> "X" Then
                    .TextMatrix(.RowSel, 13) = "X"
                Else
                    .TextMatrix(.RowSel, 13) = ""
                End If
            End If
        
            If m_trash_booKeyShift(2) = True Then
                selectTrashItemFrom(2) = sTrashRowJingle
                selectTrashItemTo(2) = .RowSel
                markTheseBrowserItems_Voices flxJinglesTrash, selectTrashItemFrom(2), selectTrashItemTo(2), 13
            End If
            
            prevRow = sTrashRowJingle
            sTrashRowJingle = flxJinglesTrash.RowSel
            
            Call highlightThisTrashRow(flxJinglesTrash, sTrashRowJingle, 0, -1, 1, 1, 13)
        End If
    End With
    
    If defAdoMode = "mssql" Then Call setButton(btnTrash_Restore(2), True, &HC000&)
    Call setButton(btnTrash_Delete(2), True, btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesTrash_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxJinglesTrash_Click()
On Error GoTo ErrorHandler
    
    With flxJinglesTrash
        If .MouseRow = 0 Then Exit Sub
        If .TextMatrix(0, 0) = "" Then Exit Sub
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesTrash_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxJinglesTrash_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(2) = True
        Case vbKeyShift
            m_trash_booKeyShift(2) = True
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesTrash_KeyDown: " & Err.Number & " " & Erl)
End Sub

Private Sub flxJinglesTrash_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(2) = False
        Case vbKeyShift
            m_trash_booKeyShift(2) = False
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesTrash_KeyUp: " & Err.Number & " " & Erl)
End Sub

Private Sub flxClxTrash_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    Dim selRow As Long
    Dim thisID As Long ' only check is valid row or empty

    With flxClxTrash
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub

        If Button = 1 Then
            Dim prevRow As Long

            trashDataID = checkLongNumeric(.TextMatrix(selRow, 0))
            trashDataTitle = .TextMatrix(selRow, 2)
            
            If m_trash_booKeyCtrl(3) = True Then
                selectTrashItem(3) = .RowSel
                
                If .TextMatrix(.RowSel, 15) <> "X" Then
                    .TextMatrix(.RowSel, 15) = "X"
                Else
                    .TextMatrix(.RowSel, 15) = ""
                End If
            End If
            
            If m_trash_booKeyShift(3) = True Then
                selectTrashItemFrom(3) = sTrashRowClx
                selectTrashItemTo(3) = .RowSel
                markTheseBrowserItems_Voices flxClxTrash, selectTrashItemFrom(3), selectTrashItemTo(3), 15
            End If

            prevRow = sTrashRowClx
            sTrashRowClx = flxClxTrash.RowSel
            
            Call highlightThisTrashRow(flxClxTrash, sTrashRowClx, 0, -1, 1, 1, 15)
        End If
    End With

    Call setButton(btnTrash_Restore(3), True, &HC000&)
    Call setButton(btnTrash_Delete(3), True, btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxClxTrash_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxClxTrash_Click()
On Error GoTo ErrorHandler

    With flxClxTrash
        If .MouseRow = 0 Then Exit Sub
        If .TextMatrix(0, 0) = "" Then Exit Sub
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxClxTrash_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxClxTrash_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(3) = True
        Case vbKeyShift
            m_trash_booKeyShift(3) = True
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxClxTrash_KeyDown: " & Err.Number & " " & Erl)
End Sub

Private Sub flxClxTrash_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(3) = False
        Case vbKeyShift
            m_trash_booKeyShift(3) = False
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxClxTrash_KeyUp: " & Err.Number & " " & Erl)
End Sub

Private Sub flxVoiceTrash_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    Dim thisID As Long ' only check is valid row or empty
    
    With flxVoiceTrash
        selRow = .MouseRow
        If selRow = 0 Then Exit Sub
        thisID = checkLongNumeric(.TextMatrix(selRow, 0))
        If thisID = 0 Then Exit Sub
        
        If Button = 1 Then
            Dim prevRow As Long
            
            trashDataID = checkLongNumeric(.TextMatrix(selRow, 0))
            trashDataTitle = .TextMatrix(selRow, 2)
            
            If m_trash_booKeyCtrl(4) = True Then
                selectTrashItem(4) = .RowSel
                
                If .TextMatrix(.RowSel, 13) <> "X" Then
                    .TextMatrix(.RowSel, 13) = "X"
                Else
                    .TextMatrix(.RowSel, 13) = ""
                End If
            End If
            
            If m_trash_booKeyShift(4) = True Then
                selectTrashItemFrom(4) = sTrashRowVoice
                selectTrashItemTo(4) = .RowSel
                markTheseBrowserItems_Voices flxVoiceTrash, selectTrashItemFrom(4), selectTrashItemTo(4), 13
            End If
            
            prevRow = CLng(sTrashRowVoice)
            sTrashRowVoice = flxVoiceTrash.RowSel
                     
            Call highlightThisTrashRow(flxVoiceTrash, sTrashRowVoice, 0, -1, 1, 1, 13)
        End If
    End With
    
    If defAdoMode = "mssql" Then Call setButton(btnTrash_Restore(4), True, &HC000&)
    Call setButton(btnTrash_Delete(4), True, btnColorRed)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxVoiceTrash_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxVoiceTrash_Click()
On Error GoTo ErrorHandler
    
    With flxVoiceTrash
        If .MouseRow = 0 Then Exit Sub
        If .TextMatrix(0, 0) = "" Then Exit Sub
        
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxVoiceTrash_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxVoiceTrash_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(4) = True
        Case vbKeyShift
            m_trash_booKeyShift(4) = True
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxVoiceTrash_KeyDown: " & Err.Number & " " & Erl)
End Sub

Private Sub flxVoiceTrash_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            m_trash_booKeyCtrl(4) = False
        Case vbKeyShift
            m_trash_booKeyShift(4) = False
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxVoiceTrash_KeyUp: " & Err.Number & " " & Erl)
End Sub

Private Sub btnTrash_Restore_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    
    ans = MsgBox(sysCaptions_common_metadata(251), vbOKCancel + vbQuestion, defApplicationName)
    '"Visszaállítja a kiválasztott hanganyago(ka)t?"
    If ans <> vbOK Then Exit Sub
    
    fraMainProgressbar.Visible = True
    fraMainProgressbar.ZOrder 0
    
    Select Case Index
        Case 0
            deleteThisOrSelectedSound "restoreback", "Trash: visszaállítás", "D", flxSongsTrash, trashDataID, 0, 13, _
                           selectTrashItem(0), selectTrashItemFrom(0), selectTrashItemTo(0), _
                          asxMainProgressbar, pgbMainProgressBar
                          
            
            Call WriteDatabaseUpdated("songs")
            
            Refresh_Database 0, True

        Case 2
            deleteThisOrSelectedSound "restoreback", "Trash: visszaállítás", "S", flxJinglesTrash, trashDataID, 0, 13, _
                           selectTrashItem(2), selectTrashItemFrom(2), selectTrashItemTo(2), _
                          asxMainProgressbar, pgbMainProgressBar
            
            
            Call WriteDatabaseUpdated("jingles")
            'Call WriteDatabaseUpdated("sigcomp")
            
            Refresh_Database 2, True
            
        Case 3
            deleteThisOrSelectedCLX "restoreback", "Trash: visszaállítás", flxClxTrash, trashDataID, _
                                                selectTrashItem(3), selectTrashItem(3), selectTrashItem(3), _
                                            asxMainProgressbar, pgbMainProgressBar, 15
            
            
            Call WriteDatabaseUpdated("clx")
            
            Refresh_Database 3, True
            
        Case 4
            deleteThisOrSelectedSound "restoreback", "Trash: visszaállítás", "V", flxVoiceTrash, trashDataID, 0, 13, _
                           selectTrashItem(4), selectTrashItemFrom(4), selectTrashItemTo(4), _
                          asxMainProgressbar, pgbMainProgressBar

            
            Call WriteDatabaseUpdated("voices")
            
            Refresh_Database 4, True
            

    End Select
    
    DataGetMetaDataTrash
    fraMainProgressbar.Visible = False
    
Exit Sub
ErrorHandler:
    fraMainProgressbar.Visible = False
    Call ErrorLogWrite("ERR", "btnTrash_Restore_Click: " & Err.Number & " " & Erl)
End Sub

Private Sub btnTrash_Delete_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    
    ans = MsgBox("Véglegesen törli a kiválasztott hanganyago(ka)t?", vbOKCancel + vbQuestion, defApplicationName)
    
    If ans <> vbOK Then Exit Sub
    
    fraMainProgressbar.Visible = True
    fraMainProgressbar.ZOrder 0
    
    Select Case Index
        Case 0
            deleteThisOrSelectedSound "finaldelete", "Trash: végleges törlés", "D", flxSongsTrash, trashDataID, 0, 13, _
                           selectTrashItem(0), selectTrashItemFrom(0), selectTrashItemTo(0), _
                          asxMainProgressbar, pgbMainProgressBar
                          
        Case 2
            deleteThisOrSelectedSound "finaldelete", "Trash: végleges törlés", "S", flxJinglesTrash, trashDataID, 0, 13, _
                           selectTrashItem(2), selectTrashItemFrom(2), selectTrashItemTo(2), _
                          asxMainProgressbar, pgbMainProgressBar
            
        Case 3
            deleteThisOrSelectedCLX "finaldelete", "Trash: végleges törlés", flxClxTrash, trashDataID, _
                                                selectTrashItem(3), selectTrashItem(3), selectTrashItem(3), _
                                            asxMainProgressbar, pgbMainProgressBar, 15
        
        Case 4
            deleteThisOrSelectedSound "finaldelete", "Trash: végleges törlés", "V", flxVoiceTrash, trashDataID, 0, 13, _
                           selectTrashItem(4), selectTrashItemFrom(4), selectTrashItemTo(4), _
                          asxMainProgressbar, pgbMainProgressBar
    End Select
    
    DataGetMetaDataTrash
    fraMainProgressbar.Visible = False
    
Exit Sub
ErrorHandler:
    fraMainProgressbar.Visible = False
    Call ErrorLogWrite("ERR", "btnTrash_Delete_Click: " & Err.Number & " " & Erl)
End Sub

Private Sub btnTrash_SendToTrash_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim ans As Integer
    
    ans = MsgBox("Trash-be küldi a lejárt hanganyagokat?", vbOKCancel + vbQuestion, defApplicationName)
    
    If ans <> vbOK Then Exit Sub
    
    fraMainProgressbar.Visible = True
    fraMainProgressbar.ZOrder 0
    
    Select Case Index
        Case 0
            manageTrashNow "D", frm42NetGrouping, "Lejárt hanganyagok Trash-ba küldése", asxMainProgressbar, asxMainProgressbar, pgbMainProgressBar
            
            Call WriteDatabaseUpdated("songs")
            Refresh_Database (0), True
            
        Case 2
            manageTrashNow "S", frm42NetGrouping, "Lejárt hanganyagok Trash-ba küldése", asxMainProgressbar, asxMainProgressbar, pgbMainProgressBar
            
            
            Call WriteDatabaseUpdated("jingles")
            
            Refresh_Database (2), True
            
        Case 4
            manageTrashNow "V", frm42NetGrouping, "Lejárt hanganyagok Trash-ba küldése", asxMainProgressbar, asxMainProgressbar, pgbMainProgressBar
            
            Call WriteDatabaseUpdated("voices")
            Refresh_Database 4, True
            
    End Select
    
    DataGetMetaDataTrash
    fraMainProgressbar.Visible = False
    
Exit Sub
ErrorHandler:
    fraMainProgressbar.Visible = False
    Call ErrorLogWrite("ERR", "btnTrash_SendToTrash_Click: " & Err.Description & " " & Erl)
End Sub

'***************************************************************************************
'***************************************************************************************
'***************************************************************************************
'*** common
'***************************************************************************************
'***************************************************************************************
'***************************************************************************************

Private Sub Form_Resize()
On Error GoTo ErrorHandler
    
    If Me.WindowState = 1 Then Exit Sub
    
    resizeGroupingElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "grouping resize: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeGroupingElements()
On Error GoTo ErrorHandler
    
    Dim formWidth As Single
    Dim formHeight As Single
    
    formWidth = Me.Width / Screen.TwipsPerPixelX
    formHeight = (Me.Height / Screen.TwipsPerPixelY)
    
       
    
    fraMainProgressbar.Left = (Me.Width / (2 * Screen.TwipsPerPixelX)) - fraMainProgressbar.Width / 2
    fraMainProgressbar.top = (Me.Height / (2 * Screen.TwipsPerPixelY)) - fraMainProgressbar.Height / 2
 
    
    ' grouping
'    If pctGrouping(0).Visible = True Then
        Call setMetaDataGroupingLayout_SongCategory(frm42NetGrouping, formWidth, formHeight, pctGrouping(0), flxSongCategory)
        btnGrouping_AddNew(0).top = Me.Height - 600
        btnGrouping_Delete(0).top = btnGrouping_AddNew(0).top
        chkGrouping_CompactingSongs.top = btnGrouping_AddNew(0).top
        
    'End If
    
    'If pctGrouping(2).Visible = True Then
        Call setMetaDataGroupingLayout_JingleGroups(frm42NetGrouping, formWidth, formHeight, pctGrouping(2), flxJingleGroups)
        btnGrouping_AddNew(2).top = Me.Height - 600
        btnGrouping_Delete(2).top = btnGrouping_AddNew(2).top
        chkGrouping_Compacting.top = btnGrouping_AddNew(2).top
        btnGrouping_CompactingSettings.top = btnGrouping_AddNew(2).top
    'End If
    
    'If pctGrouping(3).Visible = True Then
        Call setMetaDataGroupingLayout_ClxGroups(frm42NetGrouping, formWidth, formHeight, pctGrouping(3), flxCLXGroups)
        btnGrouping_AddNew(3).top = Me.Height - 600
        btnGrouping_Delete(3).top = btnGrouping_AddNew(3).top
    'End If
    
    'If pctGrouping(4).Visible = True Then
        Call setMetaDataGroupingLayout_VoiceGroups(frm42NetGrouping, formWidth, formHeight, pctGrouping(4), flxVoiceGroups)
        btnGrouping_AddNew(4).top = Me.Height - 600
        btnGrouping_Delete(4).top = btnGrouping_AddNew(4).top
        btnGrouping_SendEmailNotification(4).top = btnGrouping_AddNew(4).top
    'End If
    
    'If pctGrouping(5).Visible = True Then
        Call setMetaDataGroupingLayout_NewsGroups(frm42NetGrouping, formWidth, formHeight, pctGrouping(5))
    'End If
    
    ' trash
    'If pctTrash(0).Visible = True Then
        Call setMetaDataGroupingLayout_SongsTrash(frm42NetGrouping, formWidth, formHeight, pctTrash(0), flxSongsTrash, btnTrash_SendToTrash(0))
        btnTrash_Restore(0).top = Me.Height - 600
        btnTrash_Delete(0).top = btnTrash_Restore(0).top
        btnTrash_SendToTrash(0).top = btnTrash_Restore(0).top
    'End If
    
    'If pctTrash(2).Visible = True Then
        Call setMetaDataGroupingLayout_JinglesTrash(frm42NetGrouping, formWidth, formHeight, pctTrash(2), flxJinglesTrash, btnTrash_SendToTrash(2))
        btnTrash_Restore(2).top = Me.Height - 600
        btnTrash_Delete(2).top = btnTrash_Restore(2).top
        btnTrash_SendToTrash(2).top = btnTrash_Restore(2).top
    'End If
    
    'If pctTrash(3).Visible = True Then
        Call setMetaDataGroupingLayout_ClxTrash(frm42NetGrouping, formWidth, formHeight, pctTrash(3), flxClxTrash, btnTrash_SendToTrash(3))
        btnTrash_Restore(3).top = Me.Height - 600
        btnTrash_Delete(3).top = btnTrash_Restore(3).top
        btnTrash_SendToTrash(3).top = btnTrash_Restore(3).top
    'End If
    
    'If pctTrash(4).Visible = True Then
        Call setMetaDataGroupingLayout_VoiceTrash(frm42NetGrouping, formWidth, formHeight, pctTrash(4), flxVoiceTrash, btnTrash_SendToTrash(4))
        btnTrash_Restore(4).top = Me.Height - 600
        btnTrash_Delete(4).top = btnTrash_Restore(4).top
        btnTrash_SendToTrash(4).top = btnTrash_Restore(4).top
    'End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeGroupingElements: " & Err.Number & "  " & Err.Description)
End Sub

'***********************************************************************************************************************
'*** compacting
'***********************************************************************************************************************
Private Sub chkGrouping_CompactingSongs_Click()
On Error GoTo ErrorHandler

10    defCompactSongsEnabled = getCheckBoxValue(chkGrouping_CompactingSongs)
20    Call sWriteINI2("Compacting", "SongsEnabled", str(defCompactSongsEnabled), defCommonSettingsSelector)
30    resizeMetaDataGroupFlex_SongCategory Me.flxSongCategory
40    'If defCompactJinglesEnabled = 0 Then
50       'btnGrouping_CompactingSettings.Visible = False
60    'Else
70       'btnGrouping_CompactingSettings.Visible = True
         'setButton btnGrouping_CompactingSettings, True, &H80&
80    'End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkGrouping_CompactingSongs_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub chkGrouping_Compacting_Click()
On Error GoTo ErrorHandler

10    defCompactJinglesEnabled = getCheckBoxValue(chkGrouping_Compacting)
20    Call sWriteINI2("Compacting", "Enabled", str(defCompactJinglesEnabled), defCommonSettingsSelector)
30    resizeMetaDataGroupFlex_JingleGroups Me.flxJingleGroups
40    If defCompactJinglesEnabled = 0 Then
50       btnGrouping_CompactingSettings.Visible = False
60    Else
70       btnGrouping_CompactingSettings.Visible = True
         setButton btnGrouping_CompactingSettings, True, &H80&
80    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "chkGrouping_Compacting_Click: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub btnGrouping_CompactingSettings_Click()
On Error GoTo ErrorHandler
    
    setButton btnGrouping_CompactingSettings, False, &H80&
    Screen.MousePointer = vbHourglass
    
    frmCompactingOrder.Show
    Set frmCompactingOrder.callerForm = frm42NetGrouping
    
    setButton btnGrouping_CompactingSettings, True, &H80&

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnGrouping_CompactingSettings_Click: " & Err.Number & "  " & Err.Description & Erl)
    Resume ErrorExiting
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    chkGrouping_ShowOnlyOwnRadio(0).Caption = sysCaptions_common_expression(155)
    chkGrouping_ShowOnlyOwnRadio(2).Caption = sysCaptions_common_expression(155)
    chkGrouping_ShowOnlyOwnRadio(3).Caption = sysCaptions_common_expression(155)
    chkGrouping_ShowOnlyOwnRadio(4).Caption = sysCaptions_common_expression(155)
    
    btnGrouping_AddNew(0).Caption = sysCaptions_common_metadata(279)  ' "Új kategória"
    btnGrouping_AddNew(2).Caption = sysCaptions_common_metadata(279)
    btnGrouping_AddNew(3).Caption = sysCaptions_common_metadata(279)
    btnGrouping_AddNew(4).Caption = sysCaptions_common_metadata(279)
    
    btnGrouping_Delete(0).Caption = sysCaptions_common_metadata(280) '= "Kategória törlése"
    btnGrouping_Delete(2).Caption = sysCaptions_common_metadata(280)
    btnGrouping_Delete(3).Caption = sysCaptions_common_metadata(280)
    btnGrouping_Delete(4).Caption = sysCaptions_common_metadata(280)
    
    chkGrouping_Compacting.Caption = sysCaptions_common_metadata(278)   'Kompaktálás
    btnGrouping_CompactingSettings.Caption = sysCaptions_common_metadata(281)
    
    
    If defDebugmode = 1 Then
        tmrTrashAdmin.Enabled = True
    Else
        tmrTrashAdmin.Enabled = False
    End If
    'initGrouping_AtStart
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "grouping load: " & Err.Number & "  " & Err.Description)
End Sub
