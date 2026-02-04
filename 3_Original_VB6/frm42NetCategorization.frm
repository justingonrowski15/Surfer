VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Object = "{C8530F8A-C19C-11D2-99D6-9419F37DBB29}#1.1#0"; "ccrpprg6.ocx"
Begin VB.Form frm42NetCategorization 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFC0&
   BorderStyle     =   0  'None
   ClientHeight    =   8850
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   16155
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   590
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1077
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pctCategorization 
      Appearance      =   0  'Flat
      BackColor       =   &H00004080&
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   8415
      Index           =   1
      Left            =   480
      ScaleHeight     =   559
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   895
      TabIndex        =   22
      Top             =   1080
      Visible         =   0   'False
      Width           =   13455
      Begin VB.Frame fraSourceJingleInAutomaticSelection 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   735
         Left            =   120
         TabIndex        =   87
         Top             =   4080
         Width           =   5415
         Begin VB.Frame fraSourceJingleInAutomaticSelectionInside 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            Caption         =   "Frame1"
            ForeColor       =   &H80000008&
            Height          =   735
            Left            =   1800
            TabIndex        =   92
            Top             =   0
            Width           =   3135
            Begin AIFCmp1.asxPowerButton btnJingleInAutomaticSelection 
               Height          =   300
               Index           =   0
               Left            =   2400
               TabIndex        =   93
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "I"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnJingleInAutomaticSelection 
               Height          =   300
               Index           =   1
               Left            =   2760
               TabIndex        =   94
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "N"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin VB.Label lblGrouping 
               Alignment       =   1  'Right Justify
               Caption         =   "AUTO SELECTION"
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   5
               Left            =   0
               TabIndex        =   95
               Top             =   120
               Width           =   2175
            End
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsAutomaticSelection 
            Height          =   300
            Left            =   5040
            TabIndex        =   88
            Top             =   120
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
         End
         Begin VB.Label lblSourceJingleGroupID 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "-1"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            TabIndex        =   91
            Top             =   360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label lblSourceJingleAutoSelection 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "-1"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   840
            TabIndex        =   90
            Top             =   360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label lblJingleSourceIsAutomatic 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Label1"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   240
            TabIndex        =   89
            Top             =   120
            Visible         =   0   'False
            Width           =   1335
         End
      End
      Begin VB.Frame fraJingleSender 
         Appearance      =   0  'Flat
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4695
         Left            =   5640
         TabIndex        =   77
         Top             =   120
         Width           =   5775
         Begin MSDataListLib.DataCombo cboSetJingleInAutomatic 
            Height          =   360
            Left            =   2880
            TabIndex        =   96
            Top             =   4200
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
         Begin VB.TextBox txtJingleSearchInLine 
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
            Left            =   0
            TabIndex        =   80
            Top             =   0
            Width           =   3015
         End
         Begin VB.TextBox txtSetJingleText 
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
            Height          =   405
            Left            =   120
            TabIndex        =   79
            Top             =   4200
            Visible         =   0   'False
            Width           =   2655
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxJinglesSender 
            Height          =   3495
            Left            =   0
            TabIndex        =   78
            Top             =   480
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   6165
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
      Begin VB.Frame fraJingleGroupReceiver 
         Appearance      =   0  'Flat
         BackColor       =   &H008080FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3735
         Left            =   120
         TabIndex        =   73
         Top             =   120
         Width           =   5400
         Begin AIFCmp1.asxPowerButton btnSourceIsJingleGroup 
            Height          =   300
            Left            =   5040
            TabIndex        =   74
            Top             =   360
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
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
            SystemGraphic   =   5
         End
         Begin AIFCmp1.asxPowerButton btnCountJingleGroupReceiver 
            Height          =   300
            Left            =   5040
            TabIndex        =   75
            Top             =   0
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   6
            Clicked         =   -1  'True
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxJingleGroupReceiver 
            Height          =   3495
            Left            =   0
            TabIndex        =   76
            Top             =   0
            Width           =   4935
            _ExtentX        =   8705
            _ExtentY        =   6165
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
      Begin AIFCmp1.asxPowerButton btnSelectAllInList_Jingles 
         Height          =   300
         Left            =   10200
         TabIndex        =   81
         Top             =   4920
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   529
         FocusStyle      =   2
         BackColor       =   8454016
         HighlightColor  =   16777215
         HighlightDkColor=   -2147483648
         ShadowColor     =   -2147483640
         ShadowDkColor   =   -2147483634
         BorderStyle     =   3
         Caption         =   "S ALL"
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
      Begin AIFCmp1.asxPowerButton btnDeselect_Jingles 
         Height          =   300
         Left            =   10920
         TabIndex        =   82
         Top             =   4920
         Visible         =   0   'False
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   529
         FocusStyle      =   2
         HighlightColor  =   16777215
         HighlightDkColor=   -2147483648
         ShadowColor     =   -2147483640
         ShadowDkColor   =   -2147483634
         BorderStyle     =   3
         Caption         =   "DES"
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
      Begin AIFCmp1.asxPowerButton btnDeleteJinglesFromGroup 
         Height          =   300
         Left            =   9600
         TabIndex        =   83
         Top             =   4920
         Visible         =   0   'False
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   529
         FocusStyle      =   2
         BackColor       =   255
         HighlightColor  =   16777215
         HighlightDkColor=   -2147483648
         ShadowColor     =   -2147483640
         ShadowDkColor   =   -2147483634
         BorderStyle     =   3
         Caption         =   "DEL"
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
         TextColor       =   16777215
      End
      Begin VB.Label lblShowInfo_Jingles 
         Height          =   885
         Left            =   5640
         TabIndex        =   86
         Top             =   5400
         Width           =   5775
      End
      Begin VB.Label lblJingleCount 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5640
         TabIndex        =   84
         Top             =   4920
         Width           =   3735
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "07_categorization_jingles"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   8400
         TabIndex        =   23
         Top             =   0
         Visible         =   0   'False
         Width           =   2895
      End
   End
   Begin VB.PictureBox pctCategorization 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00008080&
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   8415
      Index           =   0
      Left            =   240
      ScaleHeight     =   559
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   943
      TabIndex        =   0
      Top             =   360
      Visible         =   0   'False
      Width           =   14175
      Begin VB.Frame fraCategoryReceiverMiddle 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   975
         Left            =   4680
         TabIndex        =   41
         Top             =   120
         Width           =   1815
         Begin AIFCmp1.asxPanel asxCategoryColor 
            Height          =   375
            Left            =   1200
            Top             =   600
            Visible         =   0   'False
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   661
            BorderStyle     =   3
            Caption         =   "B90"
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
         Begin AIFCmp1.asxPanel asxSourceCategory 
            Height          =   375
            Left            =   0
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
            Caption         =   "Kategória"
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
         End
         Begin VB.Label lblGrouping 
            Caption         =   "kategória"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   0
            Left            =   0
            TabIndex        =   43
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblSourceCategoryID 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            TabIndex        =   42
            Top             =   720
            Width           =   495
         End
      End
      Begin VB.Frame fraStyleReceiverMiddle 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   975
         Left            =   4680
         TabIndex        =   38
         Top             =   1560
         Width           =   1815
         Begin AIFCmp1.asxPanel asxSourceStyle 
            Height          =   375
            Left            =   0
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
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
         End
         Begin VB.Label lblGrouping 
            Caption         =   "stílus"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   1
            Left            =   0
            TabIndex        =   40
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblSourceStyleID 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            TabIndex        =   39
            Top             =   720
            Width           =   495
         End
      End
      Begin VB.Frame fraLanguageReceiverMiddle 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   975
         Left            =   4680
         TabIndex        =   35
         Top             =   4200
         Width           =   1815
         Begin AIFCmp1.asxPanel asxSourceLanguage 
            Height          =   375
            Left            =   0
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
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
         End
         Begin VB.Label lblGrouping 
            Caption         =   "nyelv"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   3
            Left            =   0
            TabIndex        =   37
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblSourceLanguageID 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            TabIndex        =   36
            Top             =   720
            Width           =   495
         End
      End
      Begin VB.Frame fraTempoReceiverMiddle 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         ForeColor       =   &H80000008&
         Height          =   975
         Left            =   4680
         TabIndex        =   32
         Top             =   2880
         Width           =   1815
         Begin AIFCmp1.asxPanel asxSourceTempo 
            Height          =   375
            Left            =   0
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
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
         End
         Begin VB.Label lblGrouping 
            Caption         =   "tempó"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   2
            Left            =   0
            TabIndex        =   34
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblSourceTempoID 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            TabIndex        =   33
            Top             =   720
            Width           =   495
         End
      End
      Begin VB.Frame fraActReceiverMiddle 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2175
         Left            =   4680
         TabIndex        =   28
         Top             =   5880
         Width           =   1815
         Begin AIFCmp1.asxPanel asxSourceInList 
            Height          =   375
            Left            =   0
            Top             =   1200
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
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
         End
         Begin AIFCmp1.asxPanel asxSourceAct 
            Height          =   375
            Left            =   0
            Top             =   800
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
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
         End
         Begin AIFCmp1.asxPanel asxSourceFit 
            Height          =   375
            Left            =   0
            Top             =   50
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   661
            BackColor       =   14737632
            HighlightColor  =   16777215
            HighlightDkColor=   16777215
            ShadowColor     =   16777215
            ShadowDkColor   =   16777215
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
         End
         Begin VB.Label lblSourceInListID 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1320
            TabIndex        =   31
            Top             =   1800
            Width           =   375
         End
         Begin VB.Label lblSourceActID 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1440
            TabIndex        =   30
            Top             =   480
            Width           =   375
         End
         Begin VB.Label lblSourceFitID 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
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
            Height          =   300
            Left            =   240
            TabIndex        =   29
            Top             =   360
            Width           =   375
         End
      End
      Begin VB.Frame fraSongSender 
         Appearance      =   0  'Flat
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4095
         Left            =   8400
         TabIndex        =   25
         Top             =   360
         Width           =   5295
         Begin VB.TextBox txtSongSearchInLine 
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
            Left            =   0
            TabIndex        =   27
            Top             =   0
            Width           =   3015
         End
         Begin VB.TextBox txtSetSongText 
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
            Height          =   405
            Left            =   120
            TabIndex        =   26
            Top             =   1080
            Visible         =   0   'False
            Width           =   2655
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxRecordsSender 
            Height          =   3495
            Left            =   0
            TabIndex        =   63
            Top             =   480
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   6165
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
      End
      Begin VB.Frame fraLanguageReceiverLeft 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1335
         Left            =   120
         TabIndex        =   17
         Top             =   4440
         Width           =   4080
         Begin AIFCmp1.asxPowerButton btnCountLanguageReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   18
            Top             =   360
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   6
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnRaiseLanguageReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   19
            Top             =   0
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   10
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsLanguage 
            Height          =   300
            Left            =   3720
            TabIndex        =   20
            Top             =   735
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxLanguageReceiver 
            Height          =   3495
            Left            =   0
            TabIndex        =   67
            Top             =   0
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   6165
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
      Begin VB.Frame fraTempoReceiverLeft 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1335
         Left            =   120
         TabIndex        =   13
         Top             =   3000
         Width           =   4080
         Begin AIFCmp1.asxPowerButton btnRaiseTempoReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   14
            Top             =   0
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   10
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnCountTempoReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   15
            Top             =   360
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   6
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsTempo 
            Height          =   300
            Left            =   3720
            TabIndex        =   16
            Top             =   735
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxTempoReceiver 
            Height          =   3495
            Left            =   0
            TabIndex        =   66
            Top             =   0
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   6165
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
      Begin VB.Frame fraStyleReceiverLeft 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1335
         Left            =   120
         TabIndex        =   9
         Top             =   1560
         Width           =   4080
         Begin AIFCmp1.asxPowerButton btnRaiseStyleReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   10
            Top             =   0
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   10
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnCountStyleReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   11
            Top             =   360
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   6
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsStyle 
            Height          =   300
            Left            =   3720
            TabIndex        =   12
            Top             =   735
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxStyleReceiver 
            Height          =   3495
            Left            =   0
            TabIndex        =   65
            Top             =   0
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   6165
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
      Begin VB.Frame fraCategoryReceiverLeft 
         Appearance      =   0  'Flat
         BackColor       =   &H008080FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1335
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   4080
         Begin AIFCmp1.asxPowerButton btnSourceIsCategory 
            Height          =   300
            Left            =   3720
            TabIndex        =   6
            Top             =   735
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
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
            SystemGraphic   =   5
         End
         Begin AIFCmp1.asxPowerButton btnRaiseCategoryReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   7
            Top             =   0
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   10
            Clicked         =   -1  'True
         End
         Begin AIFCmp1.asxPowerButton btnCountCategoryReceiver 
            Height          =   300
            Left            =   3720
            TabIndex        =   8
            Top             =   360
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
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
            SystemGraphic   =   6
            Clicked         =   -1  'True
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxCategoryReceiver 
            Height          =   3495
            Left            =   0
            TabIndex        =   64
            Top             =   0
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   6165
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
      Begin VB.Frame fraFitReceiver 
         Appearance      =   0  'Flat
         BackColor       =   &H008080FF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2055
         Left            =   600
         TabIndex        =   1
         Top             =   5880
         Width           =   3615
         Begin VB.Frame fraFitReceiverInside 
            BackColor       =   &H0080C0FF&
            BorderStyle     =   0  'None
            Height          =   1695
            Left            =   120
            TabIndex        =   44
            Top             =   0
            Width           =   3015
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   2
               Left            =   1560
               TabIndex        =   45
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "2"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   3
               Left            =   1920
               TabIndex        =   46
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "3"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   4
               Left            =   2280
               TabIndex        =   47
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "4"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   5
               Left            =   2640
               TabIndex        =   48
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "5"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   6
               Left            =   1200
               TabIndex        =   49
               Top             =   480
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "6"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   7
               Left            =   1560
               TabIndex        =   50
               Top             =   480
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "7"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   8
               Left            =   1920
               TabIndex        =   51
               Top             =   480
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "8"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   9
               Left            =   2280
               TabIndex        =   52
               Top             =   480
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "9"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   10
               Left            =   2640
               TabIndex        =   53
               Top             =   480
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               ShadowColor     =   -2147483635
               ShadowDkColor   =   -2147483634
               Caption         =   "10"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   1
               Left            =   1200
               TabIndex        =   54
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "1"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnActReceiver 
               Height          =   300
               Index           =   0
               Left            =   2280
               TabIndex        =   55
               Top             =   840
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "I"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnActReceiver 
               Height          =   300
               Index           =   1
               Left            =   2640
               TabIndex        =   56
               Top             =   840
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "N"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnFitReceiver 
               Height          =   300
               Index           =   0
               Left            =   840
               TabIndex        =   57
               Top             =   120
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "0"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnInListReceiver 
               Height          =   300
               Index           =   0
               Left            =   2280
               TabIndex        =   60
               Top             =   1200
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "I"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin AIFCmp1.asxPowerButton btnInListReceiver 
               Height          =   300
               Index           =   1
               Left            =   2640
               TabIndex        =   61
               Top             =   1200
               Width           =   300
               _ExtentX        =   529
               _ExtentY        =   529
               FocusStyle      =   2
               HighlightDkColor=   -2147483648
               ShadowColor     =   -2147483640
               ShadowDkColor   =   -2147483634
               Caption         =   "N"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   238
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Clicked         =   -1  'True
            End
            Begin VB.Label lblGrouping 
               Alignment       =   1  'Right Justify
               Caption         =   "Playerben"
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   7
               Left            =   1080
               TabIndex        =   62
               Top             =   1200
               Width           =   975
            End
            Begin VB.Label lblGrouping 
               Alignment       =   1  'Right Justify
               Caption         =   "tetszés"
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   6
               Left            =   480
               TabIndex        =   59
               Top             =   480
               Width           =   645
            End
            Begin VB.Label lblGrouping 
               Alignment       =   1  'Right Justify
               Caption         =   "szerkeszthetõ"
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   4
               Left            =   1080
               TabIndex        =   58
               Top             =   840
               Width           =   975
            End
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsFit 
            Height          =   300
            Left            =   3240
            TabIndex        =   2
            Top             =   120
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsAct 
            Height          =   300
            Left            =   3240
            TabIndex        =   3
            Top             =   840
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
            Appearance      =   1
         End
         Begin AIFCmp1.asxPowerButton btnSourceIsInList 
            Height          =   300
            Left            =   3240
            TabIndex        =   4
            Top             =   1200
            Width           =   300
            _ExtentX        =   529
            _ExtentY        =   529
            FocusStyle      =   2
            HighlightDkColor=   -2147483648
            ShadowColor     =   -2147483640
            ShadowDkColor   =   -2147483634
            BorderStyle     =   3
            Caption         =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            SystemGraphic   =   5
         End
      End
      Begin AIFCmp1.asxPowerButton btnDeleteAll 
         Height          =   300
         Left            =   10920
         TabIndex        =   68
         Top             =   4560
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         BackColor       =   255
         BorderStyle     =   3
         Caption         =   "DELETE"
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
      Begin AIFCmp1.asxPowerButton btnSelectAllInList_Songs 
         Height          =   300
         Left            =   12960
         TabIndex        =   69
         Top             =   4575
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   529
         FocusStyle      =   2
         BackColor       =   8454016
         HighlightColor  =   16777215
         HighlightDkColor=   -2147483648
         ShadowColor     =   -2147483640
         ShadowDkColor   =   -2147483634
         BorderStyle     =   3
         Caption         =   "S ALL"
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
      Begin AIFCmp1.asxPowerButton btnDeselect_Songs 
         Height          =   300
         Left            =   13680
         TabIndex        =   70
         Top             =   4575
         Visible         =   0   'False
         Width           =   540
         _ExtentX        =   953
         _ExtentY        =   529
         FocusStyle      =   2
         HighlightColor  =   16777215
         HighlightDkColor=   -2147483648
         ShadowColor     =   -2147483640
         ShadowDkColor   =   -2147483634
         BorderStyle     =   3
         Caption         =   "DES"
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
      Begin AIFCmp1.asxPowerButton btnDeleteSongsFromHit 
         Height          =   300
         Left            =   12000
         TabIndex        =   71
         Top             =   4560
         Visible         =   0   'False
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   529
         FocusStyle      =   2
         BackColor       =   255
         HighlightColor  =   16777215
         HighlightDkColor=   -2147483648
         ShadowColor     =   -2147483640
         ShadowDkColor   =   -2147483634
         BorderStyle     =   3
         Caption         =   "DEL HIT"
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
         TextColor       =   16777215
      End
      Begin VB.Label lblShowInfo_Songs 
         Height          =   885
         Left            =   8400
         TabIndex        =   85
         Top             =   5040
         Width           =   5535
      End
      Begin VB.Label lblSongCount 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8400
         TabIndex        =   72
         Top             =   4560
         Width           =   2415
      End
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "07_categorization_songs"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   8400
         TabIndex        =   21
         Top             =   0
         Visible         =   0   'False
         Width           =   1935
      End
   End
   Begin VB.Frame fraMainProgressbar 
      BackColor       =   &H00000080&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   975
      Left            =   0
      TabIndex        =   24
      Top             =   0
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
         Picture         =   "frm42NetCategorization.frx":0000
         Top             =   0
         Width           =   5340
      End
   End
   Begin VB.PictureBox pctCategorization 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   8775
      Index           =   2
      Left            =   0
      ScaleHeight     =   583
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   1063
      TabIndex        =   97
      Top             =   0
      Visible         =   0   'False
      Width           =   15975
      Begin VB.PictureBox pctCategoryHolder 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   4335
         Left            =   3960
         ScaleHeight     =   4305
         ScaleWidth      =   4605
         TabIndex        =   98
         Top             =   3120
         Visible         =   0   'False
         Width           =   4635
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSelectorCategory 
            Height          =   600
            Left            =   0
            TabIndex        =   99
            Tag             =   "0"
            Top             =   255
            Visible         =   0   'False
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   1058
            _Version        =   393216
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            ScrollTrack     =   -1  'True
            SelectionMode   =   1
            BorderStyle     =   0
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin AIFCmp1.asxPanel asxCategoryHolderTop 
            Height          =   255
            Left            =   0
            Top             =   0
            Width           =   4600
            _ExtentX        =   8123
            _ExtentY        =   450
            BackColor       =   128
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   238
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CaptionAlignment=   3
            Begin AIFCmp1.asxPowerButton btnExitView 
               Height          =   225
               Left            =   4350
               TabIndex        =   100
               Top             =   0
               Width           =   240
               _ExtentX        =   423
               _ExtentY        =   397
               FocusStyle      =   2
               BorderStyle     =   0
               Picture         =   "frm42NetCategorization.frx":05A3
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
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSelectorStyle 
            Height          =   615
            Left            =   0
            TabIndex        =   101
            Tag             =   "0"
            Top             =   960
            Visible         =   0   'False
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   1085
            _Version        =   393216
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            ScrollTrack     =   -1  'True
            SelectionMode   =   1
            BorderStyle     =   0
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSelectorTempo 
            Height          =   615
            Left            =   0
            TabIndex        =   102
            Tag             =   "0"
            Top             =   1680
            Visible         =   0   'False
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   1085
            _Version        =   393216
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            ScrollTrack     =   -1  'True
            SelectionMode   =   1
            BorderStyle     =   0
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSelectorLanguage 
            Height          =   615
            Left            =   0
            TabIndex        =   103
            Tag             =   "0"
            Top             =   2520
            Visible         =   0   'False
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   1085
            _Version        =   393216
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            ScrollTrack     =   -1  'True
            SelectionMode   =   1
            BorderStyle     =   0
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   238
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxSelectorJingle 
            Height          =   615
            Left            =   0
            TabIndex        =   104
            Tag             =   "0"
            Top             =   240
            Visible         =   0   'False
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   1085
            _Version        =   393216
            BackColorFixed  =   8421504
            ForeColorFixed  =   16777215
            ScrollTrack     =   -1  'True
            SelectionMode   =   1
            BorderStyle     =   0
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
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
      Begin VB.Label lblFormIs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "07_categorization_selector"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   8400
         TabIndex        =   105
         Top             =   0
         Visible         =   0   'False
         Width           =   2895
      End
   End
End
Attribute VB_Name = "frm42NetCategorization"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim selScroll As String
Dim recordSortSearch As Boolean

Dim editGridRow_Categorization As Long
Dim editGridCol_Categorization As Integer

'Dim editGridIs_Jingles As Long
Dim editGridRow_Jingles As Long
Dim editGridCol_Jingles As Integer

Dim disableCBOChangeEvent_Jingles As Boolean

Dim sSourceDrag_Songs As Boolean
Dim sSourceDrag_Jingles As Boolean

'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
'*** SONGS
'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************

'***********************************************************************************************
'** Raise down grouping
'***********************************************************************************************
Private Sub btnRaiseCategoryReceiver_Click()
On Error GoTo ErrorHandler
        
    With fraCategoryReceiverLeft
        .ZOrder 0
  
        If receiverIsRised <> "category" Then
            receiverIsRised = "category"
        Else:
            receiverIsRised = ""
        End If
    End With
    
    resizeCategorizationElements
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector RaiseCategoryReceiver: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnRaiseStyleReceiver_Click()
On Error GoTo ErrorHandler

    With fraStyleReceiverLeft
        .ZOrder 0

        If receiverIsRised <> "style" Then
            receiverIsRised = "style"
        Else:
            receiverIsRised = ""
        End If
    End With
    
    resizeCategorizationElements

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector RaiseStyleReceiver: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnRaiseTempoReceiver_Click()
On Error GoTo ErrorHandler

    With fraTempoReceiverLeft
        .ZOrder 0

        If receiverIsRised <> "tempo" Then
            receiverIsRised = "tempo"
        Else:
            receiverIsRised = ""
        End If
    End With
    
    resizeCategorizationElements

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector RaiseTempoReceiver: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnRaiseLanguageReceiver_Click()
On Error GoTo ErrorHandler

    With fraLanguageReceiverLeft
        .ZOrder 0

        If receiverIsRised <> "language" Then
            receiverIsRised = "language"
        Else:
            receiverIsRised = ""
        End If
    End With
    
    resizeCategorizationElements

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector RaiseTempoReceiver: " & Err.Number & "  " & Err.Description)
End Sub






'***********************************************************************************************
'** Souce
'***********************************************************************************************
Private Sub flxRecordsSender_Click()
On Error GoTo ErrorHandler
    
    With flxRecordsSender
        If .Rows = 1 Then Exit Sub
        
        selScroll = "records"

        If .MouseRow = 0 Then
            Dim lCol As Long
            Static m_SortColumn As Integer

            m_SortColumn = .MouseCol
            .row = 1
            .RowSel = .Rows - 1
            .col = m_SortColumn
            recordSortCol = m_SortColumn

            .Sort = flexSortStringAscending
            recordSortWay = "Asc"

            .row = 0
            For lCol = 0 To .Cols - 1
                .col = lCol
                If lCol = m_SortColumn Then
                    .CellForeColor = vbRed
                Else: .CellForeColor = vbWhite
                End If
            Next lCol

            txtSongSearchInLine.SetFocus
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector flxRecordsSender_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxRecordsSender_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler

    Dim soundID As Long
    
    hideRecordsSenderComponents
    
    If PERM_APP_06_mus_songs = False Then Exit Sub

    If txtSetSongText.Visible = True Then
        Exit Sub
        'txtSetSongText.Visible = False
    End If
    
    recordSortSearch = False

    With flxRecordsSender
        If .MouseRow = 0 Then Exit Sub
        soundID = checkLongNumeric(.TextMatrix(.RowSel, 4))

        .Redraw = False

        If Button = 1 Then
            topRecRow = .topRow
            selRecRow = .RowSel
            
            If prevRecRow < .Rows Then
                If prevRecRow > 0 And prevRecRow <> selRecRow And .TextMatrix(prevRecRow, 41) <> "!!!sel!!!" Then
                    .row = prevRecRow: .col = 0: .CellBackColor = &H80000005
                    .row = prevRecRow: .col = 1: .CellBackColor = &H80000005
                    .row = prevRecRow: .col = 2: .CellBackColor = &H80000005
                    .row = prevRecRow: .col = 3: .CellBackColor = &H80000005
                    .row = prevRecRow: .col = 19: .CellBackColor = &H80000005
                    .row = prevRecRow: .col = 39: .CellBackColor = &H80000005
                    .row = prevRecRow: .col = 40: .CellBackColor = &H80000005
                End If
            End If

            If controlPressed_Categorization Then
                If .TextMatrix(selRecRow, 41) <> "!!!sel!!!" Then
                    .TextMatrix(selRecRow, 41) = "!!!sel!!!"
                    .row = selRecRow: .col = 0: .CellBackColor = vbGreen
                    .row = selRecRow: .col = 1: .CellBackColor = vbGreen
                    .row = selRecRow: .col = 2: .CellBackColor = vbGreen
                    .row = selRecRow: .col = 3: .CellBackColor = vbGreen
                    .row = selRecRow: .col = 19: .CellBackColor = vbGreen
                    .row = selRecRow: .col = 39: .CellBackColor = vbGreen
                    .row = selRecRow: .col = 40: .CellBackColor = vbGreen
                Else
                    .TextMatrix(selRecRow, 41) = ""
                End If
            End If

            If .TextMatrix(selRecRow, 41) <> "!!!sel!!!" Then
                .row = selRecRow: .col = 0: .CellBackColor = &H80FFFF
                .row = selRecRow: .col = 1: .CellBackColor = &H80FFFF
                .row = selRecRow: .col = 2: .CellBackColor = &H80FFFF
                .row = selRecRow: .col = 3: .CellBackColor = &H80FFFF
                .row = selRecRow: .col = 19: .CellBackColor = &H80FFFF
                .row = selRecRow: .col = 39: .CellBackColor = &H80FFFF
                .row = selRecRow: .col = 40: .CellBackColor = &H80FFFF
            End If

            prevRecRow = selRecRow

            txtSongSearchInLine.text = .TextMatrix(.RowSel, 0) & " - " & .TextMatrix(.RowSel, 1)
            txtSongSearchInLine.backColor = &H8000000F

            'If soundID > 0 Then Call showInfo(selRecRow)

            If (BASS_ChannelIsActive(SPflHandle)) Then
                Call BASS_ChannelStop(SPflHandle)
                Call OffPFL
            Else
                'senderMove = True
            End If
        End If

        If .RowSel > 0 And Button = 2 Then
            Dim startCue As Long
            Dim intro As Long
            Dim nextStart As Long

            startCue = checkLongNumeric(.TextMatrix(.RowSel, 7))
            intro = checkLongNumeric(.TextMatrix(.RowSel, 8))
            nextStart = checkLongNumeric(.TextMatrix(.RowSel, 12))
            
            
            'Call playPFL("source", "D", soundID, GetTotalPath("D", soundID), _
                    .TextMatrix(.RowSel, 0) & " - " & .TextMatrix(.RowSel, 1), _
                    CDbl(startCue / 1000), _
                    CDbl(intro / 1000), CDbl(nextStart / 1000))
            'senderMove = False
        End If
        .Redraw = True
    End With

Exit Sub
ErrorHandler:
    flxRecordsSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector records mousedown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxRecordsSender_DblClick()
On Error GoTo ErrorHandler
    
    Dim thisCol As Integer
    Dim thisRow As Long
    Dim thisID As Long
    
    
    
    With flxRecordsSender
        thisRow = .MouseRow
        thisCol = .MouseCol
        thisID = checkLongNumeric(.TextMatrix(thisRow, 3))
        If thisID = 0 Then Exit Sub
        
        Select Case thisCol
            Case 1  '
                txtSetSongText.text = .TextMatrix(thisRow, 1)
                Call GridEditTextCategorization(flxRecordsSender, txtSetSongText, thisRow, 1)
            
            Case 19  '
                txtSetSongText.text = .TextMatrix(thisRow, 19)
                Call GridEditTextCategorization(flxRecordsSender, txtSetSongText, thisRow, 19)
            
            Case 39  '
                txtSetSongText.text = .TextMatrix(thisRow, 39)
                Call GridEditTextCategorization(flxRecordsSender, txtSetSongText, thisRow, 39)
           
            Case 40  '
                txtSetSongText.text = .TextMatrix(thisRow, 40)
                Call GridEditTextCategorization(flxRecordsSender, txtSetSongText, thisRow, 40)
            Case Else
                Exit Sub
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxRecordsSender_DblClick: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxRecordsSender_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case vbKeyControl
            controlPressed_Categorization = True
        Case vbKeyShift
           'm_booKeyShift(0) = True
        Case vbKeyDelete
            'deleteThisBrowserItem sSourceSelectedIndex
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxRecordsSender_KeyDown: " & Err.Number & " " & Erl)
End Sub

Private Sub flxRecordsSender_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            controlPressed_Categorization = False
        Case vbKeyShift
           'm_booKeyShift(0) = False
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxRecordsSender_KeyUp: " & Err.Number & " " & Erl)
End Sub

Private Sub hideRecordsSenderComponents()
On Error GoTo ErrorHandler
    
    txtSetSongText.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "hideRecordsSenderComponents: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub GridEditTextCategorization(grid As MSHFlexGrid, txtBox As textbox, selRow As Long, selCol As Integer)
On Error GoTo ErrorHandler

   editGridRow_Categorization = selRow
   editGridCol_Categorization = selCol

   With grid
        If selRow = 0 Then Exit Sub
        .col = selCol
        'use correct font
        txtBox.FontName = .FontName
        txtBox.fontSize = .fontSize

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
    Call ErrorLogWrite("ERR", "GridEditTextCategorization" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Private Sub txtSetSongText_KeyPress(KeyAscii As Integer)
On Error GoTo ErrorHandler

    Dim newText As String
    Dim newNumber As Integer
    
    Dim targetField As String
    Dim targetQuery As String

    If KeyAscii = 13 Then
        newText = Trim(txtSetSongText.text)
        txtSetSongText.Visible = False
        
        Select Case editGridCol_Categorization
            Case 1
                ' title
                newText = setDatabaseTextFieldNews(newText, 54)
                newText = LwrToUpprCase(newText)
                newText = Replace(newText, "'", "chr(39)")
                targetField = def_00_Title
                
            Case 19
                ' year
                newNumber = Val(txtSetSongText.text)
                targetField = def_00_Year
                
            Case 39
                ' version
                newText = setDatabaseTextFieldNews(newText, 36)
                newText = Trim(Replace$(newText, "(", ""))
                newText = Trim(Replace$(newText, ")", ""))
                newText = LwrToUpprCase(newText)
                newText = Replace(newText, "'", "chr(39)")
                targetField = def_00_Version
                
            Case 40
                ' shortinfo
                newText = setDatabaseTextFieldNews(newText, 36)
                newText = Trim(Replace$(newText, "(", ""))
                newText = Trim(Replace$(newText, ")", ""))
                newText = LwrToUpprCase(newText)
                newText = Replace(newText, "'", "chr(39)")
                targetField = def_01_ShortInfo
                
        End Select
        
        With flxRecordsSender
            Select Case editGridCol_Categorization
                Case 1, 39, 40  ' title, version, shortinfo
                    .TextMatrix(editGridRow_Categorization, editGridCol_Categorization) = newText
                    executeQuery_SQL "songs", "UPDATE " & defTblSong & " SET " & targetField & " = '" & newText & "' WHERE " & def_00_ID & " = " & .TextMatrix(editGridRow_Categorization, 3)
                Case 19 ' year
                    .TextMatrix(editGridRow_Categorization, editGridCol_Categorization) = newNumber
                    executeQuery_SQL "songs", "UPDATE " & defTblSong & " SET " & targetField & " = '" & newText & "' WHERE " & def_00_ID & " = " & .TextMatrix(editGridRow_Categorization, 3)
            End Select
        End With
        
        Call WriteDatabaseUpdated("songs")

        setFormBackAsActual frm42MetaData

    ElseIf KeyAscii = 27 Then
        txtSetSongText.Visible = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "txtSetSongText_KeyPress" & Err.Number & "  " & Err.Description)
End Sub


Private Sub btnSelectAllInList_Songs_Click()
On Error GoTo ErrorHandler

    Dim lRow As Long

    With flxRecordsSender
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .TextMatrix(lRow, 41) = "!!!sel!!!"
            .row = lRow: .col = 0: .CellBackColor = vbGreen
            .row = lRow: .col = 1: .CellBackColor = vbGreen
            .row = lRow: .col = 2: .CellBackColor = vbGreen
            .row = lRow: .col = 3: .CellBackColor = vbGreen
            .row = lRow: .col = 19: .CellBackColor = vbGreen
            .row = lRow: .col = 39: .CellBackColor = vbGreen
            .row = lRow: .col = 40: .CellBackColor = vbGreen
        Next lRow
        .Redraw = True
    End With

    Call countSelectedSongs

Exit Sub
ErrorHandler:
    flxRecordsSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector btnSelectAllInList_Songs_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnDeselect_Songs_Click()
On Error GoTo ErrorHandler

    Dim lRow As Long

    With flxRecordsSender
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .TextMatrix(lRow, 41) = ""
            .row = lRow: .col = 0: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 1: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 2: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 3: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 19: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 39: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 40: .CellBackColor = &HC0C0C0
        Next lRow
        .Redraw = True
    End With

    Call countSelectedSongs

Exit Sub
ErrorHandler:
    flxRecordsSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector btnDeselect_Songs_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Function countSelectedSongs() As Long
On Error GoTo ErrorHandler

    Dim lRow As Long
    Dim selectedItems As Integer

    With flxRecordsSender
        .Redraw = False

        For lRow = 1 To .Rows - 1
            If .TextMatrix(lRow, 41) = "!!!sel!!!" Then
                selectedItems = selectedItems + 1
            End If
        Next lRow

        .Redraw = True

        lblSongCount.Caption = GetThisLangText(sysCaptions_common_metadata(258), "" & .Rows - 1) 'sysDisplay_selector_grouping(20) & .Rows - 1 & " " & sysDisplay_selector_grouping(21)
         
    End With

    If selectedItems > 0 Then
        'lblDragSelectedItems_Songs.backColor = vbGreen
        btnDeleteSongsFromHit.Enabled = True
        'frmselector.btnDeleteAll.Visible = True
    Else
        'lblDragSelectedItems_Songs.backColor = &H8000000F
        btnDeleteSongsFromHit.Enabled = False
        'frmselector.btnDeleteAll.Visible = False
    End If

    'lblDragSelectedItems_Songs.Caption = Left$(sysCaptions_selector_expression(20), 3) & ": " & selectedItems

    countSelectedSongs = selectedItems

Exit Function
ErrorHandler:
    flxRecordsSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector countSelectedSongs: " & Err.Number & "  " & Err.Description)
End Function



'***********************************************************************************************
'** Receiver
'***********************************************************************************************
Private Sub highlightThisRow(grid As MSHFlexGrid, selRow As Integer, startRow As Integer, startCol As Integer, endCol As Integer)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim lCol As Integer
    
    With grid
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .row = lRow
            
            For lCol = startCol To endCol
                .col = lCol
                .CellBackColor = .backColor
                .CellForeColor = .ForeColor
            Next lCol
        Next lRow
        
        If selRow <> -1 Then
            ' color opened
            .row = selRow
            
            For lCol = startCol To endCol
                .col = lCol
                .CellBackColor = vbGreen
                .CellForeColor = vbBlack
            Next lCol
        End If
        
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "highlightThisRowNonID: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxCategoryReceiver_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If flxCategoryReceiver.MouseRow > 0 Then highlightThisRow flxCategoryReceiver, flxCategoryReceiver.MouseRow, 1, 1, 3
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxCategoryReceiver_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub flxCategoryReceiver_Click()
On Error GoTo ErrorHandler

    With flxCategoryReceiver
        If .Rows = 1 Then Exit Sub
        If .MouseRow = 0 Then
            Dim lCol As Long
            Static m_SortColumn As Integer

            m_SortColumn = .MouseCol
            .row = 1
            .RowSel = .Rows - 1
            .col = m_SortColumn
            catSortCol = m_SortColumn

            If catSortWay = "Asc" Then
                .Sort = flexSortStringAscending
                 catSortWay = "Desc"
            ElseIf catSortWay = "Desc" Then
                .Sort = flexSortStringDescending
                 catSortWay = "Asc"
            End If

            .row = 0
            For lCol = 0 To .Cols - 1
                .col = lCol
                If lCol = m_SortColumn Then
                    .CellForeColor = vbRed
                Else: .CellForeColor = vbWhite
                End If
            Next lCol
        End If

    End With

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector category sorting: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxCategoryReceiver_DblClick()
On Error GoTo ErrorHandler
    
    If flxCategoryReceiver.MouseRow = 0 Then Exit Sub
    If PERM_APP_06_mus_songs = False Then Exit Sub
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    btnSourceIsCategory.Clicked = False
    Call btnSourceIsCategory_Click
    
Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector flxCategoryReceiver_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsCategory_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    With btnSourceIsCategory
        If .Clicked = False Then
            If flxCategoryReceiver.Rows = 1 Then Exit Sub
            If flxCategoryReceiver.RowSel = 0 Then Exit Sub

            .Clicked = True
            .backColor = &H80C0FF

            lblSourceCategoryID.Caption = flxCategoryReceiver.TextMatrix(flxCategoryReceiver.RowSel, 7)
            asxSourceCategory.Caption = flxCategoryReceiver.TextMatrix(flxCategoryReceiver.RowSel, 1)
            asxSourceCategory.backColor = &H80C0FF
            asxCategoryColor.Visible = True
            
            If flxCategoryReceiver.RowSel > 4 Then
                asxCategoryColor.backColor = flxCategoryReceiver.TextMatrix(flxCategoryReceiver.RowSel, 5)
                asxCategoryColor.Caption = flxCategoryReceiver.TextMatrix(flxCategoryReceiver.RowSel, 6)
            Else
                Select Case flxCategoryReceiver.RowSel
                    Case 1
                        asxCategoryColor.backColor = defHighCatH1Color
                        asxCategoryColor.Caption = "HIT1"
                    Case 2
                        asxCategoryColor.backColor = defHighCatH2Color
                        asxCategoryColor.Caption = "HIT2"
                    Case 3
                        asxCategoryColor.backColor = defHighCatH3Color
                        asxCategoryColor.Caption = "HIT3"
                    Case 4
                        asxCategoryColor.backColor = defReserveCatColor
                        asxCategoryColor.Caption = "RES"
                End Select
            End If
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceCategoryID.Caption = ""
            asxSourceCategory.Caption = ""
            asxSourceCategory.backColor = &H8000000F
            asxCategoryColor.Visible = False
            
            highlightThisRow flxCategoryReceiver, -1, 1, 1, 3
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsCategory_Click: " & Err.Number & "  " & Err.Description)
End Sub



Private Sub flxStyleReceiver_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If flxStyleReceiver.MouseRow > 0 Then highlightThisRow flxStyleReceiver, flxStyleReceiver.MouseRow, 1, 0, 2
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxStyleReceiver_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Private Sub flxStyleReceiver_DblClick()
On Error GoTo ErrorHandler
    
    If flxStyleReceiver.MouseRow = 0 Then Exit Sub
    If PERM_APP_06_mus_songs = False Then Exit Sub
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    btnSourceIsStyle.Clicked = False
    Call btnSourceIsStyle_Click
    
Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector flxStyleReceiver_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsStyle_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    With btnSourceIsStyle
        If .Clicked = False Then
            If flxStyleReceiver.Rows = 1 Then Exit Sub
            If flxStyleReceiver.RowSel = 0 Then Exit Sub

            .Clicked = True
            .backColor = &H80C0FF

            lblSourceStyleID.Caption = flxStyleReceiver.TextMatrix(flxStyleReceiver.RowSel, 0)
            asxSourceStyle.Caption = flxStyleReceiver.TextMatrix(flxStyleReceiver.RowSel, 1)
            asxSourceStyle.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceStyleID.Caption = ""
            asxSourceStyle.Caption = ""
            asxSourceStyle.backColor = &H8000000F
            
            highlightThisRow flxStyleReceiver, -1, 1, 0, 2
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsStyle_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxTempoReceiver_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If flxTempoReceiver.MouseRow > 0 Then highlightThisRow flxTempoReceiver, flxTempoReceiver.MouseRow, 1, 0, 2
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxTempoReceiver_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxTempoReceiver_DblClick()
On Error GoTo ErrorHandler
    
    If flxTempoReceiver.MouseRow = 0 Then Exit Sub
    If PERM_APP_06_mus_songs = False Then Exit Sub
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    btnSourceIsTempo.Clicked = False
    Call btnSourceIsTempo_Click
    
Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector flxTempoReceiver_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsTempo_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    With btnSourceIsTempo
        If .Clicked = False Then
            If flxTempoReceiver.Rows = 1 Then Exit Sub
            If flxTempoReceiver.RowSel = 0 Then Exit Sub

            .Clicked = True
            .backColor = &H80C0FF

            lblSourceTempoID.Caption = flxTempoReceiver.TextMatrix(flxTempoReceiver.RowSel, 0)
            asxSourceTempo.Caption = flxTempoReceiver.TextMatrix(flxTempoReceiver.RowSel, 1)
            asxSourceTempo.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceTempoID.Caption = ""
            asxSourceTempo.Caption = ""
            asxSourceTempo.backColor = &H8000000F
            
            highlightThisRow flxTempoReceiver, -1, 1, 0, 2
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsTempo_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxLanguageReceiver_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If flxLanguageReceiver.MouseRow > 0 Then highlightThisRow flxLanguageReceiver, flxLanguageReceiver.MouseRow, 1, 0, 2
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxLanguageReceiver_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxLanguageReceiver_DblClick()
On Error GoTo ErrorHandler
    
    If flxLanguageReceiver.MouseRow = 0 Then Exit Sub
    If PERM_APP_06_mus_songs = False Then Exit Sub
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    btnSourceIsLanguage.Clicked = False
    Call btnSourceIsLanguage_Click
    
Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector flxLanguageReceiver_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsLanguage_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    With btnSourceIsLanguage
        If .Clicked = False Then
            If flxLanguageReceiver.Rows = 1 Then Exit Sub
            If flxLanguageReceiver.RowSel = 0 Then Exit Sub

            .Clicked = True
            .backColor = &H80C0FF

            lblSourceLanguageID.Caption = flxLanguageReceiver.TextMatrix(flxLanguageReceiver.RowSel, 0)
            asxSourceLanguage.Caption = flxLanguageReceiver.TextMatrix(flxLanguageReceiver.RowSel, 1)
            asxSourceLanguage.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceLanguageID.Caption = ""
            asxSourceLanguage.Caption = ""
            asxSourceLanguage.backColor = &H8000000F
            
            highlightThisRow flxLanguageReceiver, -1, 1, 0, 2
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsLanguage_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsFit_Click()
On Error GoTo ErrorHandler

    Dim i As Integer
    Dim fit As Integer
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub

    fit = -1

    ' check is clicked
    For i = 0 To 10
        With btnFitReceiver(i)
            If .backColor = vbWhite Then
                fit = i
                Exit For
            End If
        End With
    Next i

    ' no button clicked
    If fit = -1 Then
        Exit Sub
    End If

    With btnSourceIsFit
        If .Clicked = False Then
            .Clicked = True
            .backColor = &H80C0FF

            lblSourceFitID.Caption = fit
            asxSourceFit.Caption = sysCaptions_common_metadata(127) & ": " & fit
            asxSourceFit.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceFitID.Caption = ""
            asxSourceFit.Caption = ""
            asxSourceFit.backColor = &H8000000F
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsFit_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsAct_Click()
On Error GoTo ErrorHandler

    Dim act As Integer
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub

    act = -1

    If btnActReceiver(0).backColor <> &H8000000F Then
        act = 0
    ElseIf btnActReceiver(1).backColor <> &H8000000F Then
        act = 1
    End If

    ' no button clicked
    If act = -1 Then
        Exit Sub
    End If

    With btnSourceIsAct
        If .Clicked = False Then
            .Clicked = True
            .backColor = &H80C0FF

            lblSourceActID.Caption = act

            If act = 0 Then
                asxSourceAct.Caption = sysCaptions_common_metadata(219)
            Else
                asxSourceAct.Caption = sysCaptions_common_metadata(261)
            End If
            asxSourceAct.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceActID.Caption = ""
            asxSourceAct.Caption = ""
            asxSourceAct.backColor = &H8000000F
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsAct_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsInList_Click()
On Error GoTo ErrorHandler

    Dim inList As Integer
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub

    inList = -1

    If btnInListReceiver(0).backColor <> &H8000000F Then
        inList = 0
    ElseIf btnInListReceiver(1).backColor <> &H8000000F Then
        inList = 1
    End If

    ' no button clicked
    If inList = -1 Then
        Exit Sub
    End If

    With btnSourceIsInList
        If .Clicked = False Then
            .Clicked = True
            .backColor = &H80C0FF

            lblSourceInListID.Caption = inList

            If inList = 0 Then
                asxSourceInList.Caption = sysCaptions_common_metadata(262)
            Else
                asxSourceInList.Caption = sysCaptions_selector_expression(19)
            End If
            asxSourceInList.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceInListID.Caption = ""
            asxSourceInList.Caption = ""
            asxSourceInList.backColor = &H8000000F
        End If
    End With

    showRecordsMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsInList_Click: " & Err.Number & "  " & Err.Description)
End Sub


Private Sub showRecordsMatchAllCriteria()
On Error GoTo ErrorHandler

    Dim searchQuery As String

    'flxRecordsSender.Visible = False
    recordFlexInitSelector
    
    btnDeleteSongsFromHit.Visible = False
    
    Select Case lblSourceCategoryID.Caption
        Case "h1"
            searchQuery = searchQuery & " AND " & def_07_HighCat & " = 1"
            btnDeleteSongsFromHit.Visible = True
        Case "h2"
            searchQuery = searchQuery & " AND " & def_07_HighCat & " = 2"
            btnDeleteSongsFromHit.Visible = True
        Case "h3"
            searchQuery = searchQuery & " AND " & def_07_HighCat & " = 3"
            btnDeleteSongsFromHit.Visible = True
        Case "r"
            searchQuery = searchQuery & "NonCategorized"
            btnDeleteSongsFromHit.Visible = True
        Case Else
            If IsNumeric(lblSourceCategoryID.Caption) Then searchQuery = searchQuery & " AND " & def_07_PrimCat & " = " & CLng(lblSourceCategoryID.Caption)
    End Select
    
    If IsNumeric(lblSourceStyleID.Caption) Then searchQuery = searchQuery & " AND " & def_07_Style & " = " & CLng(lblSourceStyleID.Caption)
    If IsNumeric(lblSourceTempoID.Caption) Then searchQuery = searchQuery & " AND " & def_07_Tempo & " = " & CLng(lblSourceTempoID.Caption)
    If IsNumeric(lblSourceLanguageID.Caption) Then searchQuery = searchQuery & " AND " & def_00_Language & " = " & CLng(lblSourceLanguageID.Caption)

    Dim fitString As String
    If IsNumeric(lblSourceFitID.Caption) Then
        fitString = lblSourceFitID.Caption & ". tetszés"
        searchQuery = searchQuery & " AND " & def_07_Fit & " = " & CLng(lblSourceFitID.Caption)
    End If

    Dim currentString As String
    If IsNumeric(lblSourceActID.Caption) Then
        searchQuery = searchQuery & " AND " & def_07_NoPlay & " = " & CLng(lblSourceActID.Caption)
        If lblSourceActID.Caption = 0 Then currentString = sysCaptions_common_metadata(219)
        If lblSourceActID.Caption = 1 Then currentString = sysCaptions_common_metadata(261)
    End If

    Dim prohibitedString As String
    If IsNumeric(lblSourceInListID.Caption) Then
        searchQuery = searchQuery & " AND t42song.else01 = " & CLng(lblSourceInListID.Caption)
        If lblSourceInListID.Caption = 0 Then currentString = sysCaptions_common_metadata(262)
        If lblSourceInListID.Caption = 1 Then currentString = sysCaptions_selector_expression(19)
    End If
    
    
    'Exit Sub

    'lblIndicator.Caption = "feltétel: " & lblCategoryReceiver.Caption & " " & lblStyleReceiver.Caption & " " & lblTempoReceiver.Caption & " " & lblLanguageReceiver.Caption & " " & fitString & " " & currentString & " " & prohibitedString
    Call DataGetSong_Categorization("THIS", searchQuery)
    resizeRecordFlex

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector showRecordsMatchAllCriteria: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub showJinglesMatchAllCriteria()
On Error GoTo ErrorHandler

    Dim searchQuery As String
    
    Dim thisJingleGroup As Long
    Dim thisInAutomatic As Integer
    
    ' jingle group
    thisJingleGroup = checkLongNumeric(lblSourceJingleGroupID.Caption)
    Select Case thisJingleGroup
        Case -1
            btnDeleteJinglesFromGroup.Visible = False
            searchQuery = searchQuery & " AND " & def_00_JingleGroup & " NOT IN (" & QUERY_JingleGroups & ")"
        Case 0
            btnDeleteJinglesFromGroup.Visible = False
            searchQuery = searchQuery & " AND " & def_00_JingleGroup & " = " & thisJingleGroup
        Case Else
            btnDeleteJinglesFromGroup.Visible = True
    End Select
    
    
    
    ' in automatic selection
    thisInAutomatic = checkLongNumeric(lblSourceJingleAutoSelection.Caption)
    Select Case thisInAutomatic
        Case -1
            
        Case 0
            searchQuery = searchQuery & " AND " & def_07_InAutomatic & " = " & thisInAutomatic
        Case 1
            searchQuery = searchQuery & " AND " & def_07_InAutomatic & " = " & thisInAutomatic
    End Select
    
    ' components
    btnDeleteJinglesFromGroup.Enabled = False
    
    DataGetJingles_Categorization (searchQuery)
    resizeJinglesFlex
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector showJinglesMatchAllCriteria: " & Err.Number & "  " & Err.Description)
End Sub
    
    

'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
'*** JINGLES
'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
Private Sub flxJingleGroupReceiver_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    If flxJingleGroupReceiver.MouseRow > 0 Then highlightThisRow flxJingleGroupReceiver, flxJingleGroupReceiver.MouseRow, 1, 0, 4
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxCategoryReceiver_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Private Sub flxJingleGroupReceiver_DblClick()
On Error GoTo ErrorHandler
    
    If flxJingleGroupReceiver.MouseRow = 0 Then Exit Sub
    If PERM_APP_06_mus_jingles = False Then Exit Sub
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
'
'    btnSourceIsCategory.Clicked = False
    Call btnSourceIsJingleGroup_Click
    
Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector flxCategoryReceiver_DblClick: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsJingleGroup_Click()
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    With btnSourceIsJingleGroup
        If .Clicked = False Then
            If flxJingleGroupReceiver.Rows = 1 Then Exit Sub
            If flxJingleGroupReceiver.RowSel = 0 Then Exit Sub

            .Clicked = True
            .backColor = &H80C0FF

            lblSourceJingleGroupID.Caption = flxJingleGroupReceiver.TextMatrix(flxJingleGroupReceiver.RowSel, 0)
            'asxSourceJingleGroups.Caption = flxJingleGroupReceiver.TextMatrix(flxJingleGroupReceiver.RowSel, 1)
            'asxSourceJingleGroups.backColor = &H80C0FF
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceJingleGroupID.Caption = ""
            'asxSourceJingleGroups.Caption = ""
            'asxSourceJingleGroups.backColor = &H8000000F
            
            highlightThisRow flxJingleGroupReceiver, -1, 1, 0, 4
        End If
    End With

    showJinglesMatchAllCriteria
    

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsJingleGroup_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnJingleInAutomaticSelection_Click(Index As Integer)
On Error GoTo ErrorHandler
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub
    
    If Index = 0 Then
        btnJingleInAutomaticSelection(0).backColor = vbGreen
        btnJingleInAutomaticSelection(1).backColor = &H8000000F
        
        lblJingleSourceIsAutomatic.Caption = 1
    Else
        btnJingleInAutomaticSelection(0).backColor = &H8000000F
        btnJingleInAutomaticSelection(1).backColor = vbRed
        
        lblJingleSourceIsAutomatic.Caption = 0
    End If
    
'    If btnSourceIsAutomaticSelection.Clicked = True Then
'        lblSourceJingleAutoSelection.Caption = lblJingleSourceIsAutomatic.Caption
'        setJingleSourceCaption
'        DataGetSignal
'
'        clearDragInfo
'    End If
    
    showJinglesMatchAllCriteria
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector btnJingleInAutomaticSelection_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSourceIsAutomaticSelection_Click()
On Error GoTo ErrorHandler

    Dim automatic As Integer
    
    If checkLicenceDifference(defApplicationName, True) = False Then Exit Sub

    automatic = -1
    
    If IsNumeric(lblJingleSourceIsAutomatic.Caption) = True Then
        automatic = checkNumeric(lblJingleSourceIsAutomatic.Caption)
    End If

    ' no button clicked
    If automatic = -1 Then
        Exit Sub
    End If

    With btnSourceIsAutomaticSelection
        If .Clicked = False Then
            .Clicked = True
            .backColor = &H80C0FF

            lblSourceJingleAutoSelection.Caption = automatic
        Else
            .Clicked = False
            .backColor = &H8000000F

            lblSourceJingleAutoSelection.Caption = -1
        End If
    End With
    
    showJinglesMatchAllCriteria

Exit Sub
ErrorHandler:
     Call ErrorLogWrite("ERR", "Selector btnSourceIsAct_Click: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub flxJinglesSender_Click()
On Error GoTo ErrorHandler
    
    With flxJinglesSender
        If .Rows = 1 Then Exit Sub
            
        selScroll = "jingles"

        If .MouseRow = 0 Then
            Dim lCol As Long
            Static m_SortColumn As Integer

            m_SortColumn = .MouseCol
            .row = 1
            .RowSel = .Rows - 1
            .col = m_SortColumn
            
            .Sort = flexSortStringAscending

            .row = 0
            For lCol = 0 To .Cols - 1
                .col = lCol
                If lCol = m_SortColumn Then
                    .CellForeColor = vbRed
                Else: .CellForeColor = vbWhite
                End If
            Next lCol

            txtJingleSearchInLine.SetFocus
        End If
    End With

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector records sorting: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub flxJinglesSender_DblClick()
On Error GoTo ErrorHandler
    
    Dim thisCol As Integer
    Dim thisRow As Long
    Dim thisID As Long
    
    
    
    If PERM_APP_06_mus_jingles = False Then Exit Sub
    
    
    
    With flxJinglesSender
        thisRow = .MouseRow
        thisCol = .MouseCol
        thisID = checkLongNumeric(.TextMatrix(thisRow, 3))
        If thisID = 0 Then Exit Sub
         
        Select Case thisCol
            Case 13
                cboSetJingleInAutomatic.text = ""
                Call SelectItemDataInDBCombo(cboSetJingleInAutomatic, .TextMatrix(thisRow, 14))
                Call GridEditCBOJingles(flxJinglesSender, cboSetJingleInAutomatic, thisRow, 13)
                
            Case 18
                txtSetJingleText.text = .TextMatrix(.MouseRow, 18)
                Call GridEditTextJingle(flxJinglesSender, txtSetJingleText, thisRow, 18)
            
        End Select
   End With


Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxRecordsSender_DblClick" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxJinglesSender_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrorHandler
    
    Dim thisRow As Long
    Dim soundID As Long
    Dim nextStart As Long
    
    hideJinglesSenderComponents
    
    'If txtSetjingleText.Visible = True Then Exit Sub
    
    'jingleSortSearch = False
    
    With flxJinglesSender
        thisRow = .RowSel
        
        If .MouseRow = 0 Then Exit Sub
        soundID = checkLongNumeric(.TextMatrix(thisRow, 3))
        
        .Redraw = False
        
        If Button = 1 Then
            If prevJingleRow < .Rows Then
                  If prevJingleRow > 0 And prevJingleRow <> thisRow And .TextMatrix(prevJingleRow, 20) <> "!!!sel!!!" Then
                      .row = prevJingleRow: .col = 0: .CellBackColor = &H80000005
                      .row = prevJingleRow: .col = 1: .CellBackColor = &H80000005
                      .row = prevJingleRow: .col = 13: .CellBackColor = &H80000005
                      .row = prevJingleRow: .col = 18: .CellBackColor = &H80000005
                  End If
            End If
            
            If controlPressed_Categorization = True Then
                If .TextMatrix(thisRow, 20) <> "!!!sel!!!" Then
                    .TextMatrix(thisRow, 20) = "!!!sel!!!"
                    .row = thisRow: .col = 0: .CellBackColor = vbGreen
                    .row = thisRow: .col = 1: .CellBackColor = vbGreen
                    .row = thisRow: .col = 13: .CellBackColor = vbGreen
                    .row = thisRow: .col = 18: .CellBackColor = vbGreen
                Else
                    .TextMatrix(thisRow, 20) = ""
                End If
            End If
            
            If .TextMatrix(thisRow, 20) <> "!!!sel!!!" Then
                .row = thisRow: .col = 0: .CellBackColor = &H80FFFF
                .row = thisRow: .col = 1: .CellBackColor = &H80FFFF
                .row = thisRow: .col = 13: .CellBackColor = &H80FFFF
                .row = thisRow: .col = 18: .CellBackColor = &H80FFFF
            End If
            
            prevJingleRow = thisRow
            
            txtJingleSearchInLine.text = .TextMatrix(thisRow, 0)
            txtJingleSearchInLine.backColor = &H8000000F
              
            If (BASS_ChannelIsActive(SPflHandle)) Then
                Call BASS_ChannelStop(SPflHandle)
                Call OffPFL
            Else
                'senderMove = True
            End If
            
            sSourceDrag_Songs = True
        End If
        
        If thisRow > 0 And Button = 2 Then
'            Call playPFL("source", "S", soundID, GetTotalPath("S", soundID), _
'                    .TextMatrix(thisRow, 0), _
'                    0, _
'                    0, nextStart / 1000)
            
        End If
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    flxJinglesSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector records flxJinglesSender_MouseDown: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub flxJinglesSender_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
     countSelectedJingles
End Sub

Private Sub flxJinglesSender_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case vbKeyControl
            controlPressed_Categorization = True
        Case vbKeyShift
           'm_booKeyShift(0) = True
        Case vbKeyDelete
            'deleteThisBrowserItem sSourceSelectedIndex
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesSender_KeyDown: " & Err.Number & " " & Erl)
End Sub

Private Sub flxJinglesSender_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    Select Case KeyCode
        Case vbKeyControl
            controlPressed_Categorization = False
        Case vbKeyShift
           'm_booKeyShift(0) = False
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "flxJinglesSender_KeyUp: " & Err.Number & " " & Erl)
End Sub

Private Sub hideJinglesSenderComponents()
On Error GoTo ErrorHandler
    
    txtSetJingleText.Visible = False
    cboSetJingleInAutomatic.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "hideJinglesSenderComponents: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub GridEditTextJingle(grid As MSHFlexGrid, txtBox As textbox, selRow As Long, selCol As Integer)
On Error GoTo ErrorHandler

   editGridRow_Jingles = selRow
   editGridCol_Jingles = selCol

   With grid
        If selRow = 0 Then Exit Sub
        .col = selCol
        'use correct font
        txtBox.FontName = .FontName
        txtBox.fontSize = .fontSize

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
        
        'preservedGridEditTop = txtBox.top
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GridEditTextCategorization" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Sub GridEditCBOJingles(grid As MSHFlexGrid, cbo As DataCombo, selRow As Long, selCol As Integer)
On Error GoTo ErrorHandler

   editGridRow_Jingles = selRow
   editGridCol_Jingles = selCol
   
   With grid
        If selRow = 0 Then Exit Sub
        .col = selCol
        'use correct font
        cbo.Font.name = .FontName
        cbo.Font.Size = .fontSize

        'position the edit box
        cbo.Left = .CellLeft + .Left
        cbo.top = .CellTop + .top
        cbo.Width = .CellWidth
        cbo.Visible = True
        'cbo.Locked = False
        cbo.ZOrder 0
        
        ' release boolean value, enable change event after it is visible
        disableCBOChangeEvent_Jingles = False
        
        cbo.SetFocus
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GridEditCBOJingles" & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Private Sub txtSetJingleText_KeyPress(KeyAscii As Integer)

    Dim newText As String
    Dim newNumber As Integer

    Dim targetQuery As String

    If KeyAscii = 13 Then
        Select Case editGridCol_Jingles
            Case 18 '"extID" Then
                newText = Left$(Trim(txtSetJingleText.text), 30)
                flxJinglesSender.TextMatrix(editGridRow_Jingles, editGridCol_Jingles) = newText
                targetQuery = "UPDATE " & defTblJingle & " SET " & def_00_ExtID & " = '" & Replace(newText, "'", "chr(39)") & "' WHERE " & def_00_ID & " = " & flxJinglesSender.TextMatrix(editGridRow_Jingles, 3)
                
                
        End Select
        
        If Len(targetQuery) > 0 Then executeQuery_SQL "songs", targetQuery

        txtSetJingleText.Visible = False
    ElseIf KeyAscii = 27 Then
        txtSetJingleText.Visible = False
    End If

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "txtSetJingleText_KeyPress: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboSetJingleInAutomatic_Change()
On Error GoTo ErrorHandler
    
    Dim newID As Long
    Dim newText As String
    Dim targetQuery As String
    
    ' do not act if new values added
    If disableCBOChangeEvent_Jingles = True Then Exit Sub
    
    newID = getDataCBO_ID(cboSetJingleInAutomatic)
    
    With cboSetJingleInAutomatic
        newText = .text
        flxJinglesSender.TextMatrix(editGridRow_Jingles, 14) = newID
        flxJinglesSender.TextMatrix(editGridRow_Jingles, 13) = newText
        targetQuery = "UPDATE " & defTblJingle & " SET " & def_07_InAutomatic & " = " & newID & " WHERE " & def_00_ID & " = " & flxJinglesSender.TextMatrix(editGridRow_Jingles, 3)
        If Len(targetQuery) > 0 Then Call executeQuery_SQL("songs", targetQuery)
        .Visible = False
        
        'updateVoiceGroupArraysOnChange
        'Call WriteDatabaseUpdated("uac")
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboSetJingleInAutomatic_Change" & Err.Number & "  " & Err.Description)
End Sub

Private Sub cboSetJingleInAutomatic_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler
    
    Select Case KeyCode
        Case 27
            cboSetJingleInAutomatic.Visible = False
        Case 13
            Call cboSetJingleInAutomatic_Change
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "cboSetJingleInAutomatic_KeyPress: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSelectAllInList_Jingles_Click()
On Error GoTo ErrorHandler

    Dim lRow As Long

    With flxJinglesSender
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .TextMatrix(lRow, 20) = "!!!sel!!!"
            .row = lRow: .col = 0: .CellBackColor = vbGreen
            .row = lRow: .col = 1: .CellBackColor = vbGreen
        Next lRow
        .Redraw = True
    End With

    countSelectedJingles

Exit Sub
ErrorHandler:
    flxJinglesSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector btnSelectAllInList_Jingles_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnDeselect_Jingles_Click()
On Error GoTo ErrorHandler

    Dim lRow As Long

    With flxJinglesSender
        .Redraw = False
        For lRow = 1 To .Rows - 1
            .TextMatrix(lRow, 20) = ""
            .row = lRow: .col = 0: .CellBackColor = &HC0C0C0
            .row = lRow: .col = 1: .CellBackColor = &HC0C0C0
        Next lRow
        .Redraw = True
    End With

    countSelectedJingles

Exit Sub
ErrorHandler:
    flxJinglesSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector btnDeselect_Jingles_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Function countSelectedJingles() As Long
On Error GoTo ErrorHandler

    Dim lRow As Long
    Dim selectedItems As Integer
    
    

    With flxJinglesSender
        .Redraw = False

        For lRow = 1 To .Rows - 1
            If .TextMatrix(lRow, 20) = "!!!sel!!!" Then
                selectedItems = selectedItems + 1
            End If
        Next lRow

        .Redraw = True

        lblJingleCount.Caption = GetThisLangText(sysCaptions_common_metadata(259), "" & .Rows - 1) 'sysDisplay_selector_grouping(20) & .Rows - 1 & " " & lcaption(sysCaptions_common_browser(22)) ' & " " & sysCaptions_selector_expression(20) & selectedItems
    End With

    If selectedItems > 0 Then
        'lblDragSelectedItems_Jingles.backColor = vbGreen
        btnDeleteJinglesFromGroup.Enabled = True
    Else
        'lblDragSelectedItems_Jingles.backColor = &H8000000F
        btnDeleteJinglesFromGroup.Enabled = False
    End If

    'lblDragSelectedItems_Jingles.Caption = Left$(sysCaptions_selector_expression(20), 3) & ": " & selectedItems
    
    Debug.Print "countSelectedJingles: " & selectedItems
    
    countSelectedJingles = selectedItems

Exit Function
ErrorHandler:
    flxJinglesSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector countSelectedJingles: " & Err.Number & "  " & Err.Description)
End Function
'***************************************************************************************************
'***************************************************************************************************
'***************************************************************************************************
'*** COMON
'***************************************************************************************************
'***************************************************************************************************
'***************************************************************************************************


Public Sub resizeCategorizationElements()
On Error GoTo ErrorHandler
    
    Dim formWidth As Single
    Dim formHeight As Single
    
    formWidth = Me.Width / Screen.TwipsPerPixelX
    formHeight = (Me.Height / Screen.TwipsPerPixelY)
       
    With fraMainProgressbar
        .Left = (Me.Width / (2 * Screen.TwipsPerPixelX)) - .Width / 2
        .top = (Me.Height / (2 * Screen.TwipsPerPixelY)) - .Height / 2
    End With
    
    ' songs
    Call setMetaDataCategorizationLayout_Songs(frm42NetCategorization, formWidth, formHeight, pctCategorization(0))
    
    ' jingles
    Call setMetaDataCategorizationLayout_Jingles(frm42NetCategorization, formWidth, formHeight, pctCategorization(1))
    
    
    ' grouping
'    If pctGrouping(0).Visible = True Then
        'Call setMetaDataGroupingLayout_SongCategory(frm42NetGrouping, formWidth, formHeight, pctGrouping(0), flxSongCategory)
        'btnGrouping_AddNew(0).Top = Me.Height - 600
        'btnGrouping_Delete(0).Top = btnGrouping_AddNew(0).Top
    'End If
    
    'If pctGrouping(2).Visible = True Then
        'Call setMetaDataGroupingLayout_JingleGroups(frm42NetGrouping, formWidth, formHeight, pctGrouping(2), flxJingleGroups)
        'btnGrouping_AddNew(2).Top = Me.Height - 600
        'btnGrouping_Delete(2).Top = btnGrouping_AddNew(2).Top
        'chkGrouping_Compacting.Top = btnGrouping_AddNew(2).Top
        'btnGrouping_CompactingSettings.Top = btnGrouping_AddNew(2).Top
    'End If
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeCategorizationElements: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub openMetaDataCategorizationByFlag()
On Error GoTo ErrorHandler
    
    ' categorization
    pctCategorization(0).Visible = False
    pctCategorization(1).Visible = False
    
    Select Case metaDataFlagIs
        Case "D"
            pctCategorization(0).Visible = True
        Case "S"
            pctCategorization(1).Visible = True
    End Select
    
    resizeCategorizationElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "openMetaDataCategorizationByFlag: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Resize()
On Error GoTo ErrorHandler
    
    If Me.WindowState = 1 Then Exit Sub
    
    resizeCategorizationElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "categorization resize: " & Err.Number & "  " & Err.Description)
End Sub

' key functions
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrorHandler

    'Call addLogEvent("" & KeyCode & " " & vbKeyDelete)

    Select Case KeyCode
        Case vbKeyControl
            controlPressed_Categorization = True
    End Select


Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Form_KeyDown: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler

    createPermissionsForSelector
        
    setMetaDataCategorizationOnStart
    
    fillReceiver "category"
    fillReceiver "style"
    fillReceiver "tempo"
    fillReceiver "language"
    
    fillReceiver "jingles"

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "categorization load: " & Err.Number & "  " & Err.Description)
End Sub
