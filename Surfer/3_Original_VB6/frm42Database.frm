VERSION 5.00
Object = "{C30897B9-75AC-11D2-94E3-000000000000}#1.4#0"; "arbutton.ocx"
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frm42Database 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adatbázis"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   225
   ClientWidth     =   14340
   ControlBox      =   0   'False
   Icon            =   "frm42Database.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   14340
   StartUpPosition =   3  'Windows Default
   Begin AIFCmp1.asxPowerButton btnFilterGroupsByPerformer 
      Height          =   300
      Left            =   3800
      TabIndex        =   32
      Top             =   1200
      Width           =   645
      _ExtentX        =   1138
      _ExtentY        =   529
      FocusStyle      =   2
      BackColor       =   33023
      HighlightDkColor=   -2147483630
      ShadowColor     =   -2147483634
      BorderStyle     =   3
      Caption         =   "find >>"
      CaptionTextAlignment=   0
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
   Begin AIFCmp1.asxPowerButton btnAddPerformerToGroup 
      Height          =   300
      Left            =   3000
      TabIndex        =   29
      Top             =   1200
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   529
      FocusStyle      =   2
      BackColor       =   49152
      HighlightDkColor=   -2147483630
      ShadowColor     =   -2147483634
      BorderStyle     =   3
      Caption         =   "copy >>"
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
   Begin VB.TextBox txtItemsCommand 
      Appearance      =   0  'Flat
      Height          =   855
      Left            =   12600
      MultiLine       =   -1  'True
      TabIndex        =   30
      Top             =   3840
      Width           =   1335
   End
   Begin VB.TextBox txtGroupItemID 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      Enabled         =   0   'False
      Height          =   285
      Left            =   13560
      TabIndex        =   27
      Top             =   4440
      Width           =   735
   End
   Begin VB.TextBox txtGroupID 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      Enabled         =   0   'False
      Height          =   285
      Left            =   8280
      TabIndex        =   26
      Top             =   4680
      Width           =   855
   End
   Begin ARButtonCtrl.ARButton cmdItemDelete 
      Height          =   420
      Left            =   13840
      TabIndex        =   23
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":000C
      PictureDown     =   "frm42Database.frx":03EF
      PictureDisabled =   "frm42Database.frx":07D2
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   4845
      ScaleHeight     =   465
      ScaleWidth      =   4635
      TabIndex        =   21
      Top             =   0
      Width           =   4665
      Begin VB.Label lblGroupTitle 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   240
         TabIndex        =   22
         Top             =   140
         Width           =   4200
      End
   End
   Begin VB.TextBox txtGroupSel 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Left            =   4845
      MaxLength       =   60
      TabIndex        =   20
      Top             =   4995
      Width           =   4665
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   9600
      ScaleHeight     =   465
      ScaleWidth      =   4635
      TabIndex        =   13
      Top             =   0
      Width           =   4665
      Begin VB.Label lblSelGroup 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   240
         TabIndex        =   14
         Top             =   140
         Width           =   4200
      End
   End
   Begin AIFCmp1.asxPowerButton OKButton 
      Height          =   420
      Left            =   3960
      TabIndex        =   11
      Top             =   5445
      Width           =   750
      _ExtentX        =   1323
      _ExtentY        =   741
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
   Begin VB.TextBox txtSelectedID 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      Enabled         =   0   'False
      Height          =   405
      Left            =   2760
      TabIndex        =   2
      Top             =   4560
      Width           =   495
   End
   Begin VB.TextBox txtDatabaseSel 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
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
      Left            =   80
      MaxLength       =   60
      TabIndex        =   1
      Top             =   4995
      Width           =   4665
   End
   Begin VB.TextBox txtDatabaseID 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      Enabled         =   0   'False
      Height          =   405
      Left            =   3360
      TabIndex        =   0
      Top             =   4560
      Width           =   495
   End
   Begin ARButtonCtrl.ARButton cmdDatabaseSongCancel 
      Height          =   420
      Left            =   530
      TabIndex        =   3
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":0BAB
      PictureDown     =   "frm42Database.frx":0F82
      PictureDisabled =   "frm42Database.frx":1359
   End
   Begin ARButtonCtrl.ARButton cmdDatabaseSongDelete 
      Height          =   420
      Left            =   1870
      TabIndex        =   4
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":1727
      PictureDown     =   "frm42Database.frx":1B0A
      PictureDisabled =   "frm42Database.frx":1EED
   End
   Begin ARButtonCtrl.ARButton cmdDatabaseSongNew 
      Height          =   420
      Left            =   80
      TabIndex        =   5
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Style           =   1
      BorderStyle     =   3
      Picture         =   "frm42Database.frx":22C6
      PictureDown     =   "frm42Database.frx":26A2
      PictureDisabled =   "frm42Database.frx":2A7E
   End
   Begin ARButtonCtrl.ARButton cmdDatabaseSongOK 
      Height          =   420
      Left            =   1430
      TabIndex        =   6
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":2E51
      PictureDown     =   "frm42Database.frx":3231
      PictureDisabled =   "frm42Database.frx":3611
   End
   Begin ARButtonCtrl.ARButton cmdDatabaseSongEdit 
      Height          =   420
      Left            =   980
      TabIndex        =   7
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":39E7
      PictureDown     =   "frm42Database.frx":3D9C
      PictureDisabled =   "frm42Database.frx":4151
   End
   Begin VB.PictureBox pctTitleDisplay 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   75
      ScaleHeight     =   465
      ScaleWidth      =   4635
      TabIndex        =   9
      Top             =   0
      Width           =   4665
      Begin VB.Label lblSoundTitle 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX"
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
         Height          =   300
         Left            =   240
         TabIndex        =   10
         Top             =   140
         Width           =   4200
      End
   End
   Begin AIFCmp1.asxPowerButton btnPerformerGroup 
      Height          =   420
      Left            =   3240
      TabIndex        =   12
      Top             =   5445
      Width           =   1485
      _ExtentX        =   2619
      _ExtentY        =   741
      FocusStyle      =   2
      BackColor       =   16711680
      HighlightDkColor=   -2147483630
      ShadowColor     =   -2147483634
      BorderStyle     =   3
      Caption         =   "elõadó csoportok >"
      CaptionTextAlignment=   0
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
   Begin AIFCmp1.asxToolButton btnAddKey 
      Height          =   375
      Left            =   0
      Top             =   5040
      Visible         =   0   'False
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      BorderStyle     =   3
      Caption         =   ""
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
      SystemGraphic   =   12
   End
   Begin AIFCmp1.asxToolButton btnDeleteKey 
      Height          =   375
      Left            =   0
      Top             =   5160
      Visible         =   0   'False
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      BorderStyle     =   3
      Caption         =   ""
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
      SystemGraphic   =   11
   End
   Begin ARButtonCtrl.ARButton cmdGroupCancel 
      Height          =   420
      Left            =   5295
      TabIndex        =   15
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":4504
      PictureDown     =   "frm42Database.frx":48DB
      PictureDisabled =   "frm42Database.frx":4CB2
   End
   Begin ARButtonCtrl.ARButton cmdGroupDelete 
      Height          =   420
      Left            =   6645
      TabIndex        =   16
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":5080
      PictureDown     =   "frm42Database.frx":5463
      PictureDisabled =   "frm42Database.frx":5846
   End
   Begin ARButtonCtrl.ARButton cmdGroupNew 
      Height          =   420
      Left            =   4845
      TabIndex        =   17
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Style           =   1
      BorderStyle     =   3
      Picture         =   "frm42Database.frx":5C1F
      PictureDown     =   "frm42Database.frx":5FFB
      PictureDisabled =   "frm42Database.frx":63D7
   End
   Begin ARButtonCtrl.ARButton cmdGroupOK 
      Height          =   420
      Left            =   6195
      TabIndex        =   18
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":67AA
      PictureDown     =   "frm42Database.frx":6B8A
      PictureDisabled =   "frm42Database.frx":6F6A
   End
   Begin ARButtonCtrl.ARButton cmdGroupEdit 
      Height          =   420
      Left            =   5745
      TabIndex        =   19
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Enabled         =   0   'False
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":7340
      PictureDown     =   "frm42Database.frx":76F5
      PictureDisabled =   "frm42Database.frx":7AAA
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxGroupItems 
      Height          =   4410
      Left            =   9600
      TabIndex        =   24
      Top             =   480
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   7779
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   16777215
      BackColorSel    =   4210752
      BackColorBkg    =   16777215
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxGroup 
      Height          =   4425
      Left            =   4845
      TabIndex        =   25
      Top             =   480
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   7805
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   16777215
      BackColorSel    =   4210752
      BackColorBkg    =   16777215
      GridColor       =   14737632
      GridColorFixed  =   0
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      HighLight       =   0
      GridLinesUnpopulated=   1
      ScrollBars      =   2
      SelectionMode   =   1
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
   Begin ARButtonCtrl.ARButton cmdGroupAll 
      Height          =   420
      Left            =   9100
      TabIndex        =   31
      Top             =   5445
      Width           =   420
      _ExtentX        =   741
      _ExtentY        =   741
      Caption         =   ""
      ForeColor       =   -2147483631
      ForeColorOnMouse=   -2147483632
      BackColorOnMouse=   14737632
      BorderColor     =   16777215
      BackColor       =   -2147483638
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ShowFocus       =   2
      Style           =   1
      BorderStyle     =   2
      Picture         =   "frm42Database.frx":7E5D
      PictureDown     =   "frm42Database.frx":81FD
      PictureDisabled =   "frm42Database.frx":859D
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxDatabase 
      Height          =   4425
      Left            =   75
      TabIndex        =   8
      Top             =   480
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   7805
      _Version        =   393216
      BackColor       =   12632256
      FixedCols       =   0
      BackColorSel    =   8421504
      BackColorBkg    =   12632256
      GridColor       =   14737632
      GridColorFixed  =   0
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      HighLight       =   0
      GridLinesUnpopulated=   1
      ScrollBars      =   2
      SelectionMode   =   1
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
   Begin VB.Label lblGroupItem 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   360
      Left            =   9600
      TabIndex        =   28
      Top             =   4995
      Width           =   4665
   End
End
Attribute VB_Name = "frm42Database"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private perfArray() As String


Dim selScroll As String

' main database
Private selectedDatabaseEdit As String


Private dataUpdate As Boolean
Private dataAddNew As Boolean

Private rowhead As String
Private heading As String
Private selectQuery As String
Private selectedTable As String
Private selectedTableID As String
Private selectedTitle As String

' return item in cbo
Private selectedDatabaseCBO As Integer
Private cboItem1 As Long
Private cboItem2 As Long
Private cboItem3 As Long

' group
Private dataUpdate_Group As Boolean
Private dataAddNew_Group As Boolean


Private Const WIDTH_MIN As Long = 4890
Private Const WIDTH_MAX As Long = 14430
 
Private Sub databaseFlexInit(grid As MSHFlexGrid)
    With grid
        .Clear
        .Rows = 2
        .Cols = 3
        
        .ColWidth(0) = 0
        .ColWidth(1) = 5260
        .ColWidth(2) = 0
        
        ' Column headings.
        .TextMatrix(0, 1) = ""
        
        .FixedRows = 1
        .FixedCols = 0
        .Rows = .Rows - 1
    End With
End Sub

Private Function setDatabaseFlexRecordset(query As String, grid As MSHFlexGrid) As Recordset
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim rs As adodb.Recordset
    
    ' check frm42netdatabase.conSQLsongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New adodb.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    
    If rs.RecordCount > 0 Then
        Set grid.DataSource = rs
    Else
        grid.Clear
        grid.Rows = 1  ' this is important to be the same as by .Rows > 1 in DatabaseGetSignal
        Exit Function
    End If
    
    For lRow = 1 To grid.Rows - 1
        grid.TextMatrix(lRow, 1) = Replace(grid.TextMatrix(lRow, 1), "chr(39)", "'")
    Next lRow
  
    rs.close
    Set rs = Nothing

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database setDatabaseFlexRecordset: " & Err.Number & "  " & Err.description & " " & Erl)
    Set rs = Nothing
End Function





'*****************************************************************************************************************
'*****************************************************************************************************************
'*** MAIN DATABASE
'*****************************************************************************************************************
'*****************************************************************************************************************
Private Sub cmdDatabaseSongNew_Click()
On Error GoTo ErrorHandler

    Call Data_Enabled_Main(True)
    
    dataUpdate = False
    dataAddNew = True
    
    txtDatabaseSel.text = ""
    txtDatabaseSel.SetFocus
    
    txtDatabaseID.text = ""
    
    
    cmdDatabaseSongEdit.Enabled = False
    cmdDatabaseSongNew.Enabled = False
    cmdDatabaseSongCancel.Enabled = True
    cmdDatabaseSongOK.Enabled = True
    cmdDatabaseSongDelete.Enabled = False
    
    Call setButton(OKButton, False, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdDatabaseSongNew_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdDatabaseSongCancel_Click()
On Error GoTo ErrorHandler

    Call Data_Enabled_Main(False)
    
    dataUpdate = False
    dataAddNew = False
    
    cmdDatabaseSongNew.Enabled = True
    cmdDatabaseSongCancel.Enabled = False
    cmdDatabaseSongOK.Enabled = False
    If txtDatabaseID.text <> "" Then
        cmdDatabaseSongEdit.Enabled = True
        cmdDatabaseSongDelete.Enabled = True
    End If
    
    Call setButton(OKButton, True, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdDatabaseSongCancel_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdDatabaseSongEdit_Click()
On Error GoTo ErrorHandler

    Call Data_Enabled_Main(True)
    
    dataUpdate = True
    dataAddNew = False
    
    cmdDatabaseSongEdit.Enabled = False
    cmdDatabaseSongNew.Enabled = False
    cmdDatabaseSongCancel.Enabled = True
    cmdDatabaseSongOK.Enabled = True
    cmdDatabaseSongDelete.Enabled = False
    
    Call setButton(OKButton, False, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdDatabaseSongEdit_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdDatabaseSongOK_Click()
On Error GoTo ErrorHandler

    Dim dataID As Long
    Call Data_Enabled_Main(False)
    
    If dataAddNew = True Then
        If txtDatabaseSel <> "" Then
            dataID = songAddSub(selectedTable, selectedTableID, selectedTitle, txtDatabaseSel.text)
            txtDatabaseID.text = dataID
            Call databaseFlexInit(flxDatabase)
            Call setDatabaseFlexRecordset(selectQuery, flxDatabase)
            If dataID > 0 Then Call getMSHFlexRowByID("flxDatabase", CLng(dataID))
        Else
            
        End If
    End If
    
    If dataUpdate = True Then
        If Len(txtDatabaseSel) > 0 Then
            dataID = CLng(txtDatabaseID.text)
            Call songUpdateSub(selectedTable, selectedTableID, selectedTitle, Trim(txtDatabaseSel.text), dataID)
            Call databaseFlexInit(flxDatabase)
            Call setDatabaseFlexRecordset(selectQuery, flxDatabase)
            If dataID > 0 Then Call getMSHFlexRowByID("flxDatabase", CLng(dataID))
        Else
        
        End If
        
    End If
    
    perfArray = getAngleArray_Main("database performer", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
        
    cmdDatabaseSongNew.Enabled = True
    cmdDatabaseSongCancel.Enabled = False
    cmdDatabaseSongOK.Enabled = False
    
    If txtDatabaseID.text <> "" Then
        cmdDatabaseSongEdit.Enabled = True
        cmdDatabaseSongDelete.Enabled = True
    End If
    
    dataUpdate = False
    dataAddNew = False
    
    Call setButton(OKButton, True, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdDatabaseSongOK_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdDatabaseSongDelete_Click()
On Error GoTo ErrorHandler

    Dim ans As Integer
    
    ans = MsgBox(sysMessages_editor_question(12) & vbNewLine & txtDatabaseSel.text, vbOKCancel + vbQuestion, defApplicationName)    '"Biztos törli?"
        If (ans = vbOK) Then
            cmdDatabaseSongEdit.Enabled = False
            cmdDatabaseSongDelete.Enabled = False
            
            Call songDelete(selectedTable, selectedTableID, txtDatabaseID.text)
            Call databaseFlexInit(flxDatabase)
            Call setDatabaseFlexRecordset(selectQuery, flxDatabase)
            
            txtDatabaseSel.text = sysMessages_editor_info(64) & ": " & txtDatabaseSel.text  '"törölve: "
            'EnableCloseButton frmSoundSource.hWnd, False
            
            dataUpdate = False
            dataAddNew = False
            
            perfArray = getAngleArray_Main("database performer", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
        End If
        
  Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdDatabaseSongDelete_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub



Private Sub flxDatabase_Click()
On Error GoTo ErrorHandler

    selScroll = "maindatabase"
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxDatabase_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub flxDatabase_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    
    btnAddPerformerToGroup.Visible = False
    btnFilterGroupsByPerformer.Visible = False
    
    'Debug.Print btnPerformerGroup.Tag
    
    If btnPerformerGroup.Tag <> "open" Then
        Call highlightThisRow(flxDatabase, flxDatabase.MouseRow)
        Call updateNow(flxDatabase.MouseRow)
        Exit Sub
    End If
    
    With flxDatabase
        btnAddPerformerToGroup.Top = .CellTop + .Top - 20
        btnFilterGroupsByPerformer.Top = btnAddPerformerToGroup.Top
        
        btnFilterGroupsByPerformer.Visible = True
        
        If checkLongNumeric(txtGroupID.text) > 0 Then
            btnAddPerformerToGroup.Visible = True
        Else
            btnAddPerformerToGroup.Visible = False
        End If
        
        Call highlightThisRow(flxDatabase, .MouseRow)
        Call updateNow(.MouseRow)
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxDatabase_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub flxDatabase_Scroll()
On Error GoTo ErrorHandler
    
    btnAddPerformerToGroup.Visible = False
    btnFilterGroupsByPerformer.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxDatabase_Scroll: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub updateNow(selRow As Long)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    ID = checkLongNumeric(flxDatabase.TextMatrix(selRow, 0))
    txtDatabaseID.text = ID
    txtDatabaseSel.text = flxDatabase.TextMatrix(selRow, 1)
    
    Call Data_Enabled_Main(False)
    
    dataUpdate = False
    dataAddNew = False
    
    cmdDatabaseSongNew.Enabled = True
    cmdDatabaseSongOK.Enabled = False
    
    If ID > 0 Then
        cmdDatabaseSongEdit.Enabled = True
        cmdDatabaseSongDelete.Enabled = True
        cmdDatabaseSongCancel.Enabled = False
    Else
        cmdDatabaseSongEdit.Enabled = False
        cmdDatabaseSongDelete.Enabled = False
        cmdDatabaseSongCancel.Enabled = False
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database updateNow: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub Data_Enabled_Main(toEnable As Boolean)
On Error GoTo ErrorHandler
    
    With txtDatabaseSel
        If toEnable = True Then
            .backColor = &HFFFFFF
            .Locked = False
        Else
            .backColor = &HE0E0E0
            .Locked = True
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database Data_Enabled: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

'*****************************************************************************************************************
'*****************************************************************************************************************
'*** PERFORMER group DATABASE
'*****************************************************************************************************************
'*****************************************************************************************************************
Private Sub cmdGroupNew_Click()
On Error GoTo ErrorHandler

    Call Data_Enabled_Group(True)
    
    dataUpdate_Group = False
    dataAddNew_Group = True
   
    txtGroupID.text = ""
    
    cmdGroupEdit.Enabled = False
    cmdGroupNew.Enabled = False
    cmdGroupCancel.Enabled = True
    cmdGroupOK.Enabled = True
    cmdGroupDelete.Enabled = False
    
    
    Call setButton(OKButton, False, btnColorOrange)
    
    Call Data_Enabled_Group(True)
    txtGroupSel.text = sysMessages_editor_info(66) & Format(flxGroup.Rows, "0000")
    txtGroupSel.SetFocus
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdDatabaseSongNew_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdGroupCancel_Click()
On Error GoTo ErrorHandler

    Call Data_Enabled_Group(False)
    
    dataUpdate_Group = False
    dataAddNew_Group = False
    
    cmdGroupNew.Enabled = True
    cmdGroupCancel.Enabled = False
    cmdGroupOK.Enabled = False
    If txtGroupID.text <> "" Then
        cmdGroupEdit.Enabled = True
        cmdGroupDelete.Enabled = True
    End If
    
    Call setButton(OKButton, True, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdGroupCancel_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdGroupEdit_Click()
On Error GoTo ErrorHandler

    Call Data_Enabled_Group(True)
    
    dataUpdate_Group = True
    dataAddNew_Group = False
    
    cmdGroupEdit.Enabled = False
    cmdGroupNew.Enabled = False
    cmdGroupCancel.Enabled = True
    cmdGroupOK.Enabled = True
    cmdGroupDelete.Enabled = False
    
    Call setButton(OKButton, False, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdGroupEdit_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdGroupOK_Click()
On Error GoTo ErrorHandler

    Dim dataID As Long
    Dim editedRow As Long
     
    If dataAddNew_Group = True Then
        If Trim(txtGroupSel.text) <> "" Then
            dataID = songAddSub(defTblMetaDataPerformerGroup, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, Trim(txtGroupSel.text))
            txtGroupID.text = dataID
            Call databaseFlexInit(flxGroup)
            Call setDatabaseFlexRecordset(Query_Select_Table_PerformerGroup, flxGroup)
            If dataID > 0 Then editedRow = getMSHFlexRowByID("flxGroup", dataID)
        End If
    ElseIf dataUpdate_Group = True Then
        If Trim(txtGroupSel.text) <> "" Then
            dataID = CLng(txtGroupID.text)
            Call songUpdateSub(defTblMetaDataPerformerGroup, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title, Trim(txtGroupSel.text), dataID)
            Call databaseFlexInit(flxGroup)
            Call setDatabaseFlexRecordset(Query_Select_Table_PerformerGroup, flxGroup)
            If dataID > 0 Then editedRow = getMSHFlexRowByID("flxGroup", dataID)
        End If
    End If
        
    cmdGroupNew.Enabled = True
    cmdGroupCancel.Enabled = False
    cmdGroupOK.Enabled = False
    
    If dataID > 0 Then
        cmdGroupEdit.Enabled = True
        cmdGroupDelete.Enabled = True
    End If
    
    dataUpdate_Group = False
    dataAddNew_Group = False
    
    Call highlightThisRow(flxGroup, editedRow)
    Call updateNow_Group(editedRow)
    
    Call setButton(OKButton, True, btnColorOrange)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdGroupOK_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdGroupDelete_Click()
On Error GoTo ErrorHandler

    Dim ans As Integer
    
    ans = MsgBox(sysMessages_editor_question(26) & vbNewLine & txtGroupSel.text, vbOKCancel + vbQuestion, defApplicationName)    '"Biztos törli?"
        If (ans = vbOK) Then
            cmdGroupEdit.Enabled = False
            cmdGroupDelete.Enabled = False
            
            Call songDelete(defTblMetaDataPerformerGroup, defMetaDataForeignKeyTable_ID, Trim(txtGroupID.text))
            Call databaseFlexInit(flxGroup)
            Call setDatabaseFlexRecordset(Query_Select_Table_PerformerGroup, flxGroup)
            
            Call setPerformer_GroupsID_Array
            
            txtGroupID.text = 0
            txtGroupSel.text = ""
            'EnableCloseButton frmSoundSource.hWnd, False
            
            dataUpdate_Group = False
            dataAddNew_Group = False
            
            flxGroupItems.Rows = 0
            lblSelGroup.Caption = ""
            lblGroupItem.Caption = ""
            txtGroupItemID.text = 0
            
            btnAddPerformerToGroup.Visible = False
            btnFilterGroupsByPerformer.Visible = False
        End If
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdGroupDelete_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdGroupAll_Click()
On Error GoTo ErrorHandler

    Call databaseFlexInit(flxGroup)
    Call setDatabaseFlexRecordset(Query_Select_Table_PerformerGroup, flxGroup)
        
    Call databaseFlexInit(flxGroupItems)
    
    Call highlightThisRow(flxGroup, 0)
    Call updateNow_Group(0)
    
    Call highlightThisRow(flxGroupItems, 0)
    Call updateNow_GroupItem(0)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdGroupAll_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub


Private Sub flxGroup_Click()
On Error GoTo ErrorHandler
    
    selScroll = "group"
    
    
    cmdGroupNew.Enabled = True
    cmdGroupCancel.Enabled = False
    cmdGroupOK.Enabled = False
    
    With flxGroup
        Call highlightThisRow(flxGroup, .MouseRow)
        Call updateNow_Group(.MouseRow)
    End With
    
    Call highlightThisRow(flxGroupItems, 0)
    Call updateNow_GroupItem(0)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxGroup_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub flxGroup_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
On Error GoTo ErrorHandler
    
    Dim selRow As Long
    
    With flxGroup
        selRow = .MouseRow
        
        .col = 1
        .row = 0
        .ColSel = .Cols - 1
        .RowSel = .Rows - 1
        .FillStyle = flexFillRepeat
        .CellBackColor = .backColor
        .CellForeColor = .foreColor
        
        .col = 1
        .row = selRow
        
        .ColSel = .Cols - 1
        .RowSel = selRow
        .CellBackColor = .BackColorSel
        .CellForeColor = .ForeColorSel
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxGroup_MouseDown: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub updateNow_Group(selRow As Long)
10    On Error GoTo ErrorHandler
          
          Dim ID As Long
          Dim performerCommand As String
          
20        With flxGroup
30            ID = checkLongNumeric(.TextMatrix(selRow, 0))
40            txtGroupSel.text = .TextMatrix(selRow, 1)
50            performerCommand = .TextMatrix(selRow, 2)
60            txtGroupID.text = ID
70        End With
          
80        If ID > 0 Then
90            cmdGroupDelete.Enabled = True
100           cmdGroupEdit.Enabled = True
110       Else
120           cmdGroupDelete.Enabled = False
130           cmdGroupEdit.Enabled = False
140       End If
          
150       Call Data_Enabled_Group(False)
160       txtItemsCommand.text = performerCommand
          
170       Call databaseFlexInit(flxGroupItems)
180       Call listPerformerGroupItems(performerCommand)
          
190       dataUpdate_Group = False
200       dataAddNew_Group = False
          
          
210       lblSelGroup.Caption = txtGroupSel.text
          
220   Exit Sub
ErrorHandler:
230       Call ErrorLogWrite("ERR", "frm42Database updateNow_Group: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub listPerformerGroupItems(selCommand As String)
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim commandArray() As String
    Dim selID As Long
    Dim selTitle As String
    
    Dim where As Integer
    
    If Len(Trim(selCommand)) = 0 Then Exit Sub
    
    commandArray = Split(selCommand, "|")
    
    If (Not commandArray) = True Then
    
    Else
        With flxGroupItems
            where = 1
            For i = 0 To UBound(commandArray)
                selID = checkNumeric(commandArray(i))
                
                If selID > 0 Then
                    selTitle = getAvailableElementString(perfArray, selID)
                    If Len(Trim(selTitle)) > 0 Then
                        .AddItem "", where
                        .TextMatrix(where, 0) = selID
                        .TextMatrix(where, 1) = selTitle
                        where = where + 1
                    End If
                End If
            Next i
            If .Rows > 1 Then
                .RemoveItem 0
            Else
                .Rows = 0
            End If
            .Redraw = True
        End With
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database listPerformerGroupItems: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub updateGroupByID(ID As Long, selGroupCommand As String)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim selID As Long
    
    With flxGroup
        For lRow = 0 To .Rows - 1
            selID = .TextMatrix(lRow, 0)
            If selID > 0 Then
                If selID = ID Then .TextMatrix(lRow, 2) = selGroupCommand
            End If
        Next lRow
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database updateGroupByID: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub Data_Enabled_Group(toEnable As Boolean)
On Error GoTo ErrorHandler
    
    With txtGroupSel
        If toEnable = True Then
            .backColor = &HFFFFFF
            .Locked = False
        Else
            .backColor = &HE0E0E0
            .Locked = True
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database Data_Enabled: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub


'*****************************************************************************************************************
'*****************************************************************************************************************
'*** group items
'*****************************************************************************************************************
'*****************************************************************************************************************
Private Sub flxGroupItems_Click()
On Error GoTo ErrorHandler
    
    selScroll = "groupitems"
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxGroupItems_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub flxGroupItems_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
On Error GoTo ErrorHandler
    
    Call highlightThisRow(flxGroupItems, flxGroupItems.MouseRow)
    Call updateNow_GroupItem(flxGroupItems.MouseRow)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database flxGroupItems_MouseDown: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub updateNow_GroupItem(selRow As Long)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    With flxGroupItems
        ID = checkLongNumeric(.TextMatrix(selRow, 0))
        txtGroupItemID.text = ID
    End With
    
    If ID > 0 Then
        cmdItemDelete.Enabled = True
        lblGroupItem.Caption = flxGroupItems.TextMatrix(selRow, 1)
    Else
        cmdItemDelete.Enabled = False
        lblGroupItem.Caption = ""
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database updateNow_GroupItem: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

Private Sub cmdItemDelete_Click()
On Error GoTo ErrorHandler

    Dim ans As Integer
    Dim lRow As Integer
        
    Dim selID As Long
    Dim groupID As Long
    Dim itemID As Long
    Dim newItemCommand As String
    
    ans = MsgBox(sysMessages_editor_question(27) & vbNewLine & lblGroupItem.Caption, vbOKCancel + vbQuestion, defApplicationName)    '"Biztos törli?"
        If (ans = vbOK) Then
            cmdItemDelete.Enabled = False
            
            itemID = checkLongNumeric(txtGroupItemID.text)
            groupID = checkLongNumeric(txtGroupID.text)
            
            ' collect item command
            With flxGroupItems
                For lRow = 0 To .Rows - 1
                    selID = checkLongNumeric(.TextMatrix(lRow, 0))
                    If selID > 0 Then
                        If selID <> itemID Then
                            newItemCommand = newItemCommand & selID & "|"
                        End If
                    End If
                Next lRow
                txtItemsCommand.text = newItemCommand
            End With
            
            Call executeQuery_Main("UPDATE " & defTblMetaDataPerformerGroup & " SET " & defSongPerfGroupCommand & " = '" & newItemCommand & "' WHERE " & defMetaDataForeignKeyTable_ID & " = " & groupID)
            
            Call setPerformer_GroupsID_Array
            
            Call databaseFlexInit(flxGroupItems)
            Call listPerformerGroupItems(newItemCommand)
            Call updateGroupByID(groupID, newItemCommand)
            
            lblGroupItem.Caption = ""
            txtGroupItemID.text = ""
        End If
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database cmdItemDelete_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

'*****************************************************************************************************************
'*****************************************************************************************************************
'*** BUTTONS
'*****************************************************************************************************************
'*****************************************************************************************************************
Private Sub OKButton_Click()
On Error GoTo ErrorHandler
    
    Call RefreshSoundSource
    
    If FormCount("frmImportSongsToDatabase") > 0 Then
        Call RefreshDatabasesInImport
    End If
    
    defDatabaseLeft = Me.Left
    defDatabaseTop = Me.Top
    Call sWriteINI2("Layout", "DatabaseLeft", str(defDatabaseLeft), INIFileNameThisApp)
    Call sWriteINI2("Layout", "DatabaseTop", str(defDatabaseTop), INIFileNameThisApp)
    
    Unload Me
    Set frm42Database = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "OKButton: " & Err.Number & "  " & Err.description)
End Sub

Private Sub btnPerformerGroup_Click()
On Error GoTo ErrorHandler
    
    With btnPerformerGroup
        If .Tag = "open" Then
            Me.width = WIDTH_MIN
            '.Left = 3260
            .Caption = sysMessages_editor_info(62) & " >"
            .Tag = ""
            btnAddPerformerToGroup.Visible = False
            btnFilterGroupsByPerformer.Visible = False
        Else
            flxGroup.TopRow = 0
            flxGroup.RowSel = 0
            flxGroup_Click
            
            Me.width = WIDTH_MAX
            '.Left = 8040
            .Caption = sysMessages_editor_info(65)
            .Tag = "open"
            btnAddPerformerToGroup.Visible = False
            btnFilterGroupsByPerformer.Visible = False
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnPerformergroup_Click: " & Err.Number & "  " & Err.description)
End Sub

Private Sub btnAddPerformerToGroup_Click()
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim selID As Long
    
    Dim perfID As Long
    Dim groupID As Long
    
    Dim newItemCommand As String
    
    perfID = checkLongNumeric(txtDatabaseID.text)
    groupID = checkLongNumeric(txtGroupID.text)
    
    If groupID = 0 Then
        Exit Sub
    End If
    
    With flxGroupItems
        For lRow = 0 To .Rows - 1
            selID = checkLongNumeric(.TextMatrix(lRow, 0))
            ' already in group
            If selID = perfID Then
                Exit Sub
            End If
        Next lRow
    End With
    
    newItemCommand = txtItemsCommand.text & perfID & "|"
    
    Call executeQuery_Main("UPDATE " & defTblMetaDataPerformerGroup & " SET " & defSongPerfGroupCommand & " = '" & newItemCommand & "' WHERE " & defMetaDataForeignKeyTable_ID & " = " & groupID)
    Call setPerformer_GroupsID_Array
     
    Call databaseFlexInit(flxGroupItems)
    txtItemsCommand.text = newItemCommand
    Call listPerformerGroupItems(newItemCommand)
    Call updateGroupByID(groupID, newItemCommand)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnAddPerformerToGroup_Click: " & Err.Number & "  " & Err.description)
End Sub

Private Sub btnFilterGroupsByPerformer_Click()
10    On Error GoTo ErrorHandler
          
          Dim lRow As Integer
          
          Dim selCommand As String
          Dim commandArray() As String
          Dim i As Integer
          Dim selID As Long
          Dim performerFound As Boolean
          
          Dim searchedPerformerID As Long
          
20        searchedPerformerID = checkLongNumeric(txtDatabaseID.text)
          
30        Call databaseFlexInit(flxGroup)
40        Call setDatabaseFlexRecordset(Query_Select_Table_PerformerGroup, flxGroup)
          
50        With flxGroup
60            For lRow = .Rows - 1 To 0 Step -1
70                performerFound = False ' reset
                  
80                selCommand = Trim(.TextMatrix(lRow, 2))
90                commandArray = Split(selCommand, "|")
                  
100               If (Not commandArray) = True Then
                      
110               Else
120                   For i = 0 To UBound(commandArray)
130                       selID = checkNumeric(commandArray(i))
140                       If selID > 0 Then
150                           If selID = searchedPerformerID Then
160                               performerFound = True
170                               Exit For
180                           End If
190                       End If
200                   Next i
210               End If
                  
220               If performerFound = False Then
230                   If .Rows > 1 Then
240                       .RemoveItem lRow
250                   Else
                          Call databaseFlexInit(flxGroup)
260                       '.Rows = .Rows - 1
270                   End If
280               End If
290           Next lRow
300       End With
          
310       Call databaseFlexInit(flxGroupItems)
          
320       Call highlightThisRow(flxGroup, 0)
330       Call updateNow_Group(0)
          
340       Call highlightThisRow(flxGroupItems, 0)
350       Call updateNow_GroupItem(0)
          
360   Exit Sub
ErrorHandler:
370       Call ErrorLogWrite("ERR", "frm42Database btnFilterGroupsByPerformer_Click: " & Err.Number & "  " & Err.description & " " & Erl)
End Sub

'*****************************************************************************************************************
'*****************************************************************************************************************
'*** COMMON
'*****************************************************************************************************************
'*****************************************************************************************************************
Private Sub highlightThisRow(grid As MSHFlexGrid, selRow As Long)
On Error GoTo ErrorHandler
    
    With grid
        .Redraw = False
        .col = 1
        .row = 0
        .ColSel = .Cols - 1
        .RowSel = .Rows - 1
        .FillStyle = flexFillRepeat
        .CellBackColor = .backColor
        .CellForeColor = .foreColor
        
        ' if no ID, do not highlight
        If checkNumeric(.TextMatrix(selRow, 0)) = 0 Then
            .Redraw = True
            Exit Sub
        End If
        
        .col = 1
        .row = selRow
        
        .ColSel = .Cols - 1
        .RowSel = selRow
        .CellBackColor = .BackColorSel
        .CellForeColor = .ForeColorSel
        .Redraw = True
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "highlightThisRow: " & Err.Number & "  " & Err.description)
End Sub

Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
On Error GoTo ErrorHandler
    
    Dim NewValue As Long
    Dim Lstep As Single

    On Error Resume Next
    
    Select Case selScroll
        Case "maindatabase"
            With flxDatabase
                Lstep = 1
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
        Case "group"
            With flxGroup
                Lstep = 1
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
        Case "groupitems"
            With flxGroupItems
                Lstep = 1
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
        Call ErrorLogWrite("ERR", "frm42Database MouseScroll: " & Err.Number & "  " & Err.description)
End Sub



Private Sub RefreshSoundSource()
On Error GoTo ErrorHandler
    
    With frmSoundSource
        Select Case selectedDatabaseEdit
            Case "performer", "performergroup"
                Call fillDataCombo_Main(.cboSongPerformer, Query_Select_Table_Performer, "elõadó1")
                Call fillDataCombo_Main(.cboSongPerformer2, Query_Select_Table_Performer, "elõadó2")
                Call fillDataCombo_Main(.cboSongPerformer3, Query_Select_Table_Performer, "elõadó3")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongPerformer, cboItem1)
                If cboItem2 > 0 Then Call SelectItemDataInDBCombo(.cboSongPerformer2, cboItem2)
                If cboItem3 > 0 Then Call SelectItemDataInDBCombo(.cboSongPerformer3, cboItem3)
                Call WriteDatabaseUpdated("sonper")
            Case "media"
                Call fillDataCombo_Main(.cboSongAlbum, Query_Select_Table_Media, "album")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongPerformer2, cboItem1)
                Call WriteDatabaseUpdated("sonmed")
            Case "category"
                Call fillDataCombo_Main(.cboSongCat, Query_Select_Table_Category, "kategória")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongCat, cboItem1)
                Call WriteDatabaseUpdated("soncat")
            Case "language"
                Call fillDataCombo_Main(.cboSongLanguage, Query_Select_Table_Language, "nyelv")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongLanguage, cboItem1)
                Call WriteDatabaseUpdated("sonlan")
            Case "style"
                Call fillDataCombo_Main(.cboSongStyle, Query_Select_Table_Style, "stílus")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongStyle, cboItem1)
                Call WriteDatabaseUpdated("sonsty")
            Case "tempo"
                Call fillDataCombo_Main(.cboSongTempo, Query_Select_Table_Tempo, "tempó")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongTempo, cboItem1)
                Call WriteDatabaseUpdated("sontem")
            Case "publisher"
                Call fillDataCombo_Main(.cboSongPublisher, Query_Select_Table_Publisher, "kiadó")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongPublisher, cboItem1)
                Call WriteDatabaseUpdated("sonpub")
            Case "author"
                Call fillDataCombo_Main(.cboSongAuthor1, Query_Select_Table_Author, "szerzõ1")
                Call fillDataCombo_Main(.cboSongAuthor2, Query_Select_Table_Author, "szerzõ2")
                Call fillDataCombo_Main(.cboSongAuthor3, Query_Select_Table_Author, "szerzõ3")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongAuthor1, cboItem1)
                If cboItem2 > 0 Then Call SelectItemDataInDBCombo(.cboSongAuthor2, cboItem2)
                If cboItem3 > 0 Then Call SelectItemDataInDBCombo(.cboSongAuthor3, cboItem3)
                Call WriteDatabaseUpdated("sonaut")
        End Select
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database RefreshSoundSource: " & Err.Number & "  " & Err.description)
End Sub

Private Sub RefreshDatabasesInImport()
On Error GoTo ErrorHandler
    
    With frmImportSongsToDatabase
        Select Case selectedDatabaseEdit
            Case "performer"
                Call fillDataCombo_Main(.cboSongPerformer1, Query_Select_Table_Performer, "elõadó1")
                Call fillDataCombo_Main(.cboSongPerformer2, Query_Select_Table_Performer, "elõadó2")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongPerformer1, cboItem1)
                If cboItem2 > 0 Then Call SelectItemDataInDBCombo(.cboSongPerformer2, cboItem2)
            Case "media"
                Call fillDataCombo_Main(.cboSongAlbum, Query_Select_Table_Media, "album")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongAlbum, cboItem1)
            Case "category"
                Call fillDataCombo_Main(.cboSongCat, Query_Select_Table_Category, "kategória")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongCat, cboItem1)
            Case "language"
                Call fillDataCombo_Main(.cboSongLanguage, Query_Select_Table_Language, "nyelv")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongLanguage, cboItem1)
            Case "style"
                Call fillDataCombo_Main(.cboSongStyle, Query_Select_Table_Style, "stílus")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongStyle, cboItem1)
            Case "tempo"
                Call fillDataCombo_Main(.cboSongTempo, Query_Select_Table_Tempo, "tempó")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongTempo, cboItem1)
            Case "publisher"
                Call fillDataCombo_Main(.cboSongPublisher, Query_Select_Table_Publisher, "kiadó")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongPublisher, cboItem1)
            Case "author"
                Call fillDataCombo_Main(.cboSongAuthor1, Query_Select_Table_Author, "szerzõ1")
                Call fillDataCombo_Main(.cboSongAuthor2, Query_Select_Table_Author, "szerzõ2")
                Call fillDataCombo_Main(.cboSongAuthor3, Query_Select_Table_Author, "szerzõ3")
                If cboItem1 > 0 Then Call SelectItemDataInDBCombo(.cboSongAuthor1, cboItem1)
                If cboItem2 > 0 Then Call SelectItemDataInDBCombo(.cboSongAuthor2, cboItem2)
                If cboItem3 > 0 Then Call SelectItemDataInDBCombo(.cboSongAuthor3, cboItem3)
        End Select
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database RefreshDatabasesInImport : " & Err.Number & "  " & Err.description)
End Sub

Private Sub initAdmin()
On Error GoTo ErrorHandler
    
    txtSelectedID.Visible = False
    txtDatabaseID.Visible = False
    txtGroupItemID.Visible = False
    txtItemsCommand.Visible = False
    txtGroupID.Visible = False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database load: " & Err.Number & "  " & Err.description)
End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler
   
    Dim selectedRow As Long
    
    ''''Set Me.Icon = frmMainForm.Icon
    
    'Call OnTop(Me)
    
    'Me.Left = defDatabaseLeft
    'Me.Top = defDatabaseTop
    
    Me.width = WIDTH_MIN
    
    selectedDatabaseEdit = frmSoundSource.selectedDatabaseEdit
    selectedDatabaseCBO = frmSoundSource.selectedDatabaseCBO
    
    With frmSoundSource
        Select Case selectedDatabaseEdit
            Case "performer", "performergroup"
                rowhead = sysDisplay_editor_soundsource_songs_caption(0)
                heading = sysDisplay_editor_soundsource_songs_caption(0)
                selectQuery = Query_Select_Table_Performer
                selectedTable = defTblMetaDataPerformer
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongPerformer.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongPerformer)
                If Len(.cboSongPerformer2.text) > 0 Then cboItem2 = getDataCBO_ID(.cboSongPerformer2)
                If Len(.cboSongPerformer3.text) > 0 Then cboItem3 = getDataCBO_ID(.cboSongPerformer3)
                
                OKButton.Left = 2400
                With btnPerformerGroup
                    .Left = 3260
                    .Visible = True
                End With
                
                btnAddPerformerToGroup.Caption = sysMessages_editor_info(67)    'csoportba >>
                btnFilterGroupsByPerformer.Caption = sysMessages_editor_info(68)
                lblGroupTitle.Caption = sysMessages_editor_info(62)
                Call databaseFlexInit(flxGroup)
                Call setDatabaseFlexRecordset(Query_Select_Table_PerformerGroup, flxGroup)

                If selectedDatabaseEdit = "performer" Then
                    With btnPerformerGroup
                        .Caption = sysMessages_editor_info(62) & " >"
                        .Tag = ""
                    End With
                    Me.width = WIDTH_MIN
                Else
                    With btnPerformerGroup
                        .Caption = sysMessages_editor_info(65)
                        .Tag = "open"
                    End With
                    Me.width = WIDTH_MAX
                End If
                
                Call databaseFlexInit(flxGroupItems)
                lblSelGroup.Caption = ""
                
                perfArray = getAngleArray_Main("database performer", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
            
            Case "media"
                rowhead = "Album"
                heading = "Album"
                selectQuery = Query_Select_Table_Media
                selectedTable = defTblMetaDataMedia
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongAlbum.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongAlbum)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
            Case "category"
                rowhead = sysDisplay_editor_soundsource_songs_caption(3)
                heading = sysDisplay_editor_soundsource_songs_caption(3)
                selectQuery = Query_Select_Table_Category
                selectedTable = defTblMetaDataSongCategory
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongCat.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongCat)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
            Case "language"
                rowhead = sysDisplay_editor_soundsource_songs_caption(4)
                heading = sysDisplay_editor_soundsource_songs_caption(4)
                selectQuery = Query_Select_Table_Language
                selectedTable = defTblMetaDataLanguage
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongLanguage.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongLanguage)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
            Case "style"
                rowhead = sysDisplay_editor_soundsource_songs_caption(8)
                heading = sysDisplay_editor_soundsource_songs_caption(8)
                selectQuery = Query_Select_Table_Style
                selectedTable = defTblMetaDataSongStyle
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongStyle.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongStyle)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
            Case "tempo"
                rowhead = sysDisplay_editor_soundsource_songs_caption(9)
                heading = sysDisplay_editor_soundsource_songs_caption(9)
                selectQuery = Query_Select_Table_Tempo
                selectedTable = defTblMetaDataSongTempo
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongTempo.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongTempo)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
            Case "publisher"
                rowhead = sysDisplay_editor_soundsource_songs_caption(14)
                heading = sysDisplay_editor_soundsource_songs_caption(14)
                selectQuery = Query_Select_Table_Publisher
                selectedTable = defTblMetaDataPublisher
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongPublisher.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongPublisher)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
            Case "author"
                rowhead = sysDisplay_editor_soundsource_songs_caption(15)
                heading = sysDisplay_editor_soundsource_songs_caption(15)
                selectedTable = defTblMetaDataAuthor
                selectQuery = Query_Select_Table_Author
                selectedTableID = defMetaDataForeignKeyTable_ID
                selectedTitle = defMetaDataForeignKeyTable_Title
                If Len(.cboSongAuthor1.text) > 0 Then cboItem1 = getDataCBO_ID(.cboSongAuthor1)
                If Len(.cboSongAuthor2.text) > 0 Then cboItem2 = getDataCBO_ID(.cboSongAuthor2)
                If Len(.cboSongAuthor3.text) > 0 Then cboItem3 = getDataCBO_ID(.cboSongAuthor3)
                OKButton.Left = 3990
                btnPerformerGroup.Visible = False
        End Select
    End With
    
    Me.Caption = heading
    lblSoundTitle.Caption = heading
    Call databaseFlexInit(flxDatabase)
    Call setDatabaseFlexRecordset(selectQuery, flxDatabase)
    
    Select Case selectedDatabaseCBO
        Case 1
            If cboItem1 > 0 Then
                selectedRow = getMSHFlexRowByID("flxDatabase", cboItem1)
                Call highlightThisRow(flxDatabase, selectedRow)
                Call updateNow(selectedRow)
            Else
                Call highlightThisRow(flxDatabase, 0)
                Call updateNow(0)
            End If
        Case 2
            If cboItem2 > 0 Then
                selectedRow = getMSHFlexRowByID("flxDatabase", cboItem2)
                Call highlightThisRow(flxDatabase, selectedRow)
                Call updateNow(selectedRow)
            Else
                Call highlightThisRow(flxDatabase, 0)
                Call updateNow(0)
            End If
        Case 3
            If cboItem3 > 0 Then
                selectedRow = getMSHFlexRowByID("flxDatabase", cboItem3)
                Call highlightThisRow(flxDatabase, selectedRow)
                Call updateNow(selectedRow)
            Else
                Call highlightThisRow(flxDatabase, 0)
                Call updateNow(0)
            End If
    End Select
    
    ' hide add to performer at first
    btnAddPerformerToGroup.Visible = False
    btnFilterGroupsByPerformer.Visible = False
    
    initAdmin
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "frm42Database load: " & Err.Number & "  " & Err.description)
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
    Call ErrorLogWrite("ERR", "frm42Database Form_Activate: " & Err.Number & "  " & Err.description)
End Sub


