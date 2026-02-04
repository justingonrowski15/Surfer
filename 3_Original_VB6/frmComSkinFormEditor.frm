VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "AS-IFce1.ocx"
Begin VB.Form frmComSkinFormEditor 
   Caption         =   "Form2"
   ClientHeight    =   5535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   19830
   Icon            =   "frmComSkinFormEditor.frx":0000
   LinkTopic       =   "Form2"
   Picture         =   "frmComSkinFormEditor.frx":628A
   ScaleHeight     =   5535
   ScaleWidth      =   19830
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pctEditorResource 
      BorderStyle     =   0  'None
      Height          =   135
      Left            =   120
      Picture         =   "frmComSkinFormEditor.frx":C514
      ScaleHeight     =   135
      ScaleWidth      =   18975
      TabIndex        =   5
      Top             =   4200
      Width           =   18975
   End
   Begin VB.PictureBox pctEditorResource111 
      BorderStyle     =   0  'None
      Height          =   135
      Left            =   0
      Picture         =   "frmComSkinFormEditor.frx":C819
      ScaleHeight     =   135
      ScaleWidth      =   18975
      TabIndex        =   4
      Top             =   3480
      Width           =   18975
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00E0E0E0&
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
      Picture         =   "frmComSkinFormEditor.frx":CA42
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
      Left            =   2520
      Picture         =   "frmComSkinFormEditor.frx":D7B2
      ScaleHeight     =   600
      ScaleWidth      =   2100
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   360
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
      Picture         =   "frmComSkinFormEditor.frx":DF0D
      PictureDown     =   "frmComSkinFormEditor.frx":E09F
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
End
Attribute VB_Name = "frmComSkinFormEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

