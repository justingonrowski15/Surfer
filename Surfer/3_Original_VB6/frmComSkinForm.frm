VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Begin VB.Form frmComSkinForm 
   Caption         =   "Form2"
   ClientHeight    =   5535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8220
   Icon            =   "frmComSkinForm.frx":0000
   LinkTopic       =   "Form2"
   Picture         =   "frmComSkinForm.frx":628A
   ScaleHeight     =   5535
   ScaleWidth      =   8220
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAdmin 
      Caption         =   "stop1"
      Height          =   255
      Index           =   24
      Left            =   1440
      TabIndex        =   6
      Top             =   4440
      Width           =   615
   End
   Begin VB.CheckBox chkTimer 
      Caption         =   "main"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   5
      Top             =   1920
      Width           =   855
   End
   Begin VB.PictureBox pctEditorResource 
      BorderStyle     =   0  'None
      Height          =   135
      Left            =   840
      Picture         =   "frmComSkinForm.frx":C514
      ScaleHeight     =   135
      ScaleWidth      =   6735
      TabIndex        =   4
      Top             =   3480
      Width           =   6735
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00FFFF00&
      Height          =   285
      Left            =   4440
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   2400
      Width           =   2055
   End
   Begin VB.PictureBox picResource 
      BorderStyle     =   0  'None
      Height          =   495
      Index           =   0
      Left            =   1440
      Picture         =   "frmComSkinForm.frx":C73D
      ScaleHeight     =   495
      ScaleWidth      =   6135
      TabIndex        =   1
      Top             =   1440
      Width           =   6135
   End
   Begin VB.PictureBox picResource 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   600
      Index           =   1
      Left            =   2640
      Picture         =   "frmComSkinForm.frx":D4AD
      ScaleHeight     =   600
      ScaleWidth      =   2100
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   2100
   End
   Begin AIFCmp1.asxPowerButton jingleButton 
      Height          =   375
      Index           =   1
      Left            =   840
      TabIndex        =   2
      Top             =   2880
      Width           =   4140
      _ExtentX        =   7303
      _ExtentY        =   661
      FocusStyle      =   2
      BackColor       =   -2147483636
      BorderStyle     =   0
      Picture         =   "frmComSkinForm.frx":DC08
      PictureDown     =   "frmComSkinForm.frx":DD9A
      Caption         =   "  01234567890123456789"
      CaptionAlignment=   3
      CaptionOffsetX  =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PictureAlignment=   3
      PictureOffsetX  =   4
      TextColor       =   -2147483634
   End
   Begin AIFCmp1.asxPanel asxNetwork 
      Height          =   285
      Index           =   15
      Left            =   3720
      Top             =   4920
      Visible         =   0   'False
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   503
      BorderStyle     =   0
      BorderLeft      =   0   'False
      BorderTop       =   0   'False
      BorderRight     =   0   'False
      BorderBottom    =   0   'False
      BackColor       =   0
      Caption         =   "00:00.0 "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   255
      CaptionAlignment=   5
      Begin AIFCmp1.asxPanel asxNetwork 
         Height          =   200
         Index           =   16
         Left            =   60
         Top             =   40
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
Attribute VB_Name = "frmComSkinForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

