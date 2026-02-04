VERSION 5.00
Object = "{FBC672E3-F04D-11D2-AFA5-E82C878FD532}#5.8#0"; "as-ifce1.ocx"
Begin VB.Form frmCompactingOrder 
   Caption         =   "Idõsávok és sorrend"
   ClientHeight    =   5025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9210
   Icon            =   "frmCompactingOrder.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   9210
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   375
      Left            =   2400
      TabIndex        =   89
      Top             =   4560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Left            =   3960
      TabIndex        =   88
      Top             =   4560
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Frame fraZones 
      Height          =   4335
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9015
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   9
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   80
         Top             =   3840
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   8
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   79
         Top             =   3480
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   7
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   78
         Top             =   3120
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   77
         Top             =   2760
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   5
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   76
         Top             =   2400
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   4
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   75
         Top             =   2040
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   3
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   74
         Top             =   1680
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   2
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   73
         Top             =   1320
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   1
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   72
         Top             =   960
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup4 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   7680
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   71
         Top             =   600
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   9
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   70
         Top             =   3840
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   8
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   69
         Top             =   3480
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   7
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   68
         Top             =   3120
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   67
         Top             =   2760
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   5
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   66
         Top             =   2400
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   4
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   65
         Top             =   2040
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   3
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   64
         Top             =   1680
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   2
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   63
         Top             =   1320
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   1
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   62
         Top             =   960
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup3 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   6360
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   61
         Top             =   600
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   9
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   60
         Top             =   3840
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   8
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   59
         Top             =   3480
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   7
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   58
         Top             =   3120
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   57
         Top             =   2760
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   5
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   56
         Top             =   2400
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   4
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   55
         Top             =   2040
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   3
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   54
         Top             =   1680
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   2
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   53
         Top             =   1320
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   1
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   52
         Top             =   960
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup2 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   5040
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   51
         Top             =   600
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   9
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   50
         Top             =   3840
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   8
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   49
         Top             =   3480
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   7
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   48
         Top             =   3120
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   47
         Top             =   2760
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   5
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   46
         Top             =   2400
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   4
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   45
         Top             =   2040
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   3
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   44
         Top             =   1680
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   2
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   43
         Top             =   1320
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   1
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   42
         Top             =   960
         Width           =   1200
      End
      Begin VB.ComboBox cboGroup1 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   3720
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   41
         Top             =   600
         Width           =   1200
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   9
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   3840
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   8
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   3480
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   7
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   3120
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   2760
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   5
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   2400
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   4
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   2040
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   3
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1680
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   2
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1320
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   1
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   960
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeEnd 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   2280
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   600
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   9
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   3840
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   8
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   3480
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   7
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   3120
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   2760
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   5
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   2400
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   4
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   2040
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   3
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1680
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   2
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1320
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   1
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   960
         Width           =   855
      End
      Begin VB.ComboBox cboDispoRangeStart 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   0
         Left            =   960
         Locked          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   855
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   0
         Left            =   120
         Top             =   600
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "1. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   1
         Left            =   120
         Top             =   960
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "2. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   2
         Left            =   120
         Top             =   1320
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "3. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   3
         Left            =   120
         Top             =   1680
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "4. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   4
         Left            =   120
         Top             =   2040
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "5. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   5
         Left            =   120
         Top             =   2400
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "6. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   6
         Left            =   120
         Top             =   2760
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "7. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   7
         Left            =   120
         Top             =   3120
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "8. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   8
         Left            =   120
         Top             =   3480
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "9. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin AIFCmp1.asxPanel asxDispoRange 
         Height          =   315
         Index           =   9
         Left            =   120
         Top             =   3840
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   1
         Caption         =   "10. sáv"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   0
      End
      Begin VB.Label Label5 
         Caption         =   "Idõsávok"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   85
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7680
         TabIndex        =   84
         Top             =   240
         Width           =   1200
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   6360
         TabIndex        =   83
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5040
         TabIndex        =   82
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3720
         TabIndex        =   81
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   9
         Left            =   3240
         TabIndex        =   40
         Top             =   3840
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   8
         Left            =   3240
         TabIndex        =   39
         Top             =   3480
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   7
         Left            =   3240
         TabIndex        =   38
         Top             =   3120
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   6
         Left            =   3240
         TabIndex        =   37
         Top             =   2760
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   5
         Left            =   3240
         TabIndex        =   36
         Top             =   2400
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   4
         Left            =   3240
         TabIndex        =   35
         Top             =   2040
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   3
         Left            =   3240
         TabIndex        =   34
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   2
         Left            =   3240
         TabIndex        =   33
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   1
         Left            =   3240
         TabIndex        =   32
         Top             =   960
         Width           =   255
      End
      Begin VB.Label lblDispoRangeTo 
         Caption         =   "-ig"
         Height          =   255
         Index           =   0
         Left            =   3240
         TabIndex        =   31
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   9
         Left            =   1920
         TabIndex        =   30
         Top             =   3840
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   8
         Left            =   1920
         TabIndex        =   29
         Top             =   3480
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   7
         Left            =   1920
         TabIndex        =   28
         Top             =   3120
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   6
         Left            =   1920
         TabIndex        =   27
         Top             =   2760
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   5
         Left            =   1920
         TabIndex        =   26
         Top             =   2400
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   4
         Left            =   1920
         TabIndex        =   25
         Top             =   2040
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   3
         Left            =   1920
         TabIndex        =   24
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   2
         Left            =   1920
         TabIndex        =   23
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   1
         Left            =   1920
         TabIndex        =   22
         Top             =   960
         Width           =   255
      End
      Begin VB.Label lblDispoRange 
         Caption         =   "-tõl"
         Height          =   255
         Index           =   0
         Left            =   1920
         TabIndex        =   21
         Top             =   600
         Width           =   255
      End
   End
   Begin AIFCmp1.asxPowerButton btnEdit 
      Height          =   375
      Left            =   5880
      TabIndex        =   86
      Top             =   4560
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
   Begin AIFCmp1.asxPowerButton btnSave 
      Height          =   375
      Left            =   7560
      TabIndex        =   87
      Top             =   4560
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
End
Attribute VB_Name = "frmCompactingOrder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public callerForm As Form   'frm42NetGrouping
Dim rangeIndex As Integer

Private Sub initRanges()
On Error GoTo ErrorHandler

    Dim R As Integer
    
    For R = 0 To 9
        ' range start
        cboDispoRangeStart(R).AddItem "-"
        cboDispoRangeStart(R).AddItem "00:00"
        cboDispoRangeStart(R).AddItem "00:30"
        cboDispoRangeStart(R).AddItem "01:00"
        cboDispoRangeStart(R).AddItem "01:30"
        cboDispoRangeStart(R).AddItem "02:00"
        cboDispoRangeStart(R).AddItem "02:30"
        cboDispoRangeStart(R).AddItem "03:00"
        cboDispoRangeStart(R).AddItem "03:30"
        cboDispoRangeStart(R).AddItem "04:00"
        cboDispoRangeStart(R).AddItem "04:30"
        cboDispoRangeStart(R).AddItem "05:00"
        cboDispoRangeStart(R).AddItem "05:30"
        cboDispoRangeStart(R).AddItem "06:00"
        cboDispoRangeStart(R).AddItem "06:30"
        cboDispoRangeStart(R).AddItem "07:00"
        cboDispoRangeStart(R).AddItem "07:30"
        cboDispoRangeStart(R).AddItem "08:00"
        cboDispoRangeStart(R).AddItem "08:30"
        cboDispoRangeStart(R).AddItem "09:00"
        cboDispoRangeStart(R).AddItem "09:30"
        cboDispoRangeStart(R).AddItem "10:00"
        cboDispoRangeStart(R).AddItem "10:30"
        
        cboDispoRangeStart(R).AddItem "11:00"
        cboDispoRangeStart(R).AddItem "11:30"
        cboDispoRangeStart(R).AddItem "12:00"
        cboDispoRangeStart(R).AddItem "12:30"
        cboDispoRangeStart(R).AddItem "13:00"
        cboDispoRangeStart(R).AddItem "13:30"
        cboDispoRangeStart(R).AddItem "14:00"
        cboDispoRangeStart(R).AddItem "14:30"
        cboDispoRangeStart(R).AddItem "15:00"
        cboDispoRangeStart(R).AddItem "15:30"
        cboDispoRangeStart(R).AddItem "16:00"
        cboDispoRangeStart(R).AddItem "16:30"
        cboDispoRangeStart(R).AddItem "17:00"
        cboDispoRangeStart(R).AddItem "17:30"
        cboDispoRangeStart(R).AddItem "18:00"
        cboDispoRangeStart(R).AddItem "18:30"
        cboDispoRangeStart(R).AddItem "19:00"
        cboDispoRangeStart(R).AddItem "19:30"
        cboDispoRangeStart(R).AddItem "20:00"
        cboDispoRangeStart(R).AddItem "20:30"
        cboDispoRangeStart(R).AddItem "21:00"
        cboDispoRangeStart(R).AddItem "21:30"
        cboDispoRangeStart(R).AddItem "22:00"
        cboDispoRangeStart(R).AddItem "22:30"
        cboDispoRangeStart(R).AddItem "23:00"
        cboDispoRangeStart(R).AddItem "23:30"
        cboDispoRangeStart(R).ListIndex = 0
        
        ' range end
        cboDispoRangeEnd(R).AddItem "-"
        cboDispoRangeEnd(R).AddItem "00:29"
        cboDispoRangeEnd(R).AddItem "00:59"
        cboDispoRangeEnd(R).AddItem "01:29"
        cboDispoRangeEnd(R).AddItem "01:59"
        cboDispoRangeEnd(R).AddItem "02:29"
        cboDispoRangeEnd(R).AddItem "02:59"
        cboDispoRangeEnd(R).AddItem "03:29"
        cboDispoRangeEnd(R).AddItem "03:59"
        cboDispoRangeEnd(R).AddItem "04:29"
        cboDispoRangeEnd(R).AddItem "04:59"
        cboDispoRangeEnd(R).AddItem "05:29"
        cboDispoRangeEnd(R).AddItem "05:59"
        cboDispoRangeEnd(R).AddItem "06:29"
        cboDispoRangeEnd(R).AddItem "06:59"
        cboDispoRangeEnd(R).AddItem "07:29"
        cboDispoRangeEnd(R).AddItem "07:59"
        cboDispoRangeEnd(R).AddItem "08:29"
        cboDispoRangeEnd(R).AddItem "08:59"
        cboDispoRangeEnd(R).AddItem "09:29"
        cboDispoRangeEnd(R).AddItem "09:59"
        cboDispoRangeEnd(R).AddItem "10:29"
        
        cboDispoRangeEnd(R).AddItem "10:59"
        cboDispoRangeEnd(R).AddItem "11:29"
        cboDispoRangeEnd(R).AddItem "11:59"
        cboDispoRangeEnd(R).AddItem "12:29"
        cboDispoRangeEnd(R).AddItem "12:59"
        cboDispoRangeEnd(R).AddItem "13:29"
        cboDispoRangeEnd(R).AddItem "13:59"
        cboDispoRangeEnd(R).AddItem "14:29"
        cboDispoRangeEnd(R).AddItem "14:59"
        cboDispoRangeEnd(R).AddItem "15:29"
        cboDispoRangeEnd(R).AddItem "15:59"
        cboDispoRangeEnd(R).AddItem "16:29"
        cboDispoRangeEnd(R).AddItem "16:59"
        cboDispoRangeEnd(R).AddItem "17:29"
        cboDispoRangeEnd(R).AddItem "17:59"
        cboDispoRangeEnd(R).AddItem "18:29"
        cboDispoRangeEnd(R).AddItem "18:59"
        cboDispoRangeEnd(R).AddItem "19:29"
        cboDispoRangeEnd(R).AddItem "19:59"
        cboDispoRangeEnd(R).AddItem "20:29"
        cboDispoRangeEnd(R).AddItem "20:59"
        cboDispoRangeEnd(R).AddItem "21:29"
        cboDispoRangeEnd(R).AddItem "21:59"
        cboDispoRangeEnd(R).AddItem "22:29"
        cboDispoRangeEnd(R).AddItem "22:59"
        cboDispoRangeEnd(R).AddItem "23:29"
        cboDispoRangeEnd(R).AddItem "23:59"
        cboDispoRangeEnd(R).ListIndex = 0
    Next R

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initRanges: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub initGroups()
On Error GoTo ErrorHandler
    
    Dim R As Integer
    
    For R = 0 To 9
        cboGroup1(R).AddItem "-": cboGroup1(R).ItemData(cboGroup1(R).newIndex) = 0
        cboGroup1(R).AddItem "1. csoport": cboGroup1(R).ItemData(cboGroup1(R).newIndex) = 1
        cboGroup1(R).AddItem "2. csoport": cboGroup1(R).ItemData(cboGroup1(R).newIndex) = 2
        cboGroup1(R).AddItem "3. csoport": cboGroup1(R).ItemData(cboGroup1(R).newIndex) = 3
        cboGroup1(R).AddItem "4. csoport": cboGroup1(R).ItemData(cboGroup1(R).newIndex) = 4
        cboGroup1(R).ListIndex = 0
        
        cboGroup2(R).AddItem "-": cboGroup2(R).ItemData(cboGroup2(R).newIndex) = 0
        cboGroup2(R).AddItem "1. csoport": cboGroup2(R).ItemData(cboGroup2(R).newIndex) = 1
        cboGroup2(R).AddItem "2. csoport": cboGroup2(R).ItemData(cboGroup2(R).newIndex) = 2
        cboGroup2(R).AddItem "3. csoport": cboGroup2(R).ItemData(cboGroup2(R).newIndex) = 3
        cboGroup2(R).AddItem "4. csoport": cboGroup2(R).ItemData(cboGroup2(R).newIndex) = 4
        cboGroup2(R).ListIndex = 0
        
        cboGroup3(R).AddItem "-": cboGroup3(R).ItemData(cboGroup3(R).newIndex) = 0
        cboGroup3(R).AddItem "1. csoport": cboGroup3(R).ItemData(cboGroup3(R).newIndex) = 1
        cboGroup3(R).AddItem "2. csoport": cboGroup3(R).ItemData(cboGroup3(R).newIndex) = 2
        cboGroup3(R).AddItem "3. csoport": cboGroup3(R).ItemData(cboGroup3(R).newIndex) = 3
        cboGroup3(R).AddItem "4. csoport": cboGroup3(R).ItemData(cboGroup3(R).newIndex) = 4
        cboGroup3(R).ListIndex = 0
        
        cboGroup4(R).AddItem "-": cboGroup4(R).ItemData(cboGroup4(R).newIndex) = 0
        cboGroup4(R).AddItem "1. csoport": cboGroup4(R).ItemData(cboGroup4(R).newIndex) = 1
        cboGroup4(R).AddItem "2. csoport": cboGroup4(R).ItemData(cboGroup4(R).newIndex) = 2
        cboGroup4(R).AddItem "3. csoport": cboGroup4(R).ItemData(cboGroup4(R).newIndex) = 3
        cboGroup4(R).AddItem "4. csoport": cboGroup4(R).ItemData(cboGroup4(R).newIndex) = 4
        cboGroup4(R).ListIndex = 0
    Next R
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initGroups: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub enableComponents()
On Error GoTo ErrorHandler
    
    Dim R As Integer
    
    For R = 0 To 9
        cboDispoRangeStart(R).Locked = False
        cboDispoRangeEnd(R).Locked = False
        
        cboDispoRangeStart(R).backColor = vbWhite
        cboDispoRangeEnd(R).backColor = vbWhite
    Next R
    
    For R = 0 To 9
        cboGroup1(R).Locked = False
        cboGroup2(R).Locked = False
        cboGroup3(R).Locked = False
        cboGroup4(R).Locked = False
        
        cboGroup1(R).backColor = vbWhite
        cboGroup2(R).backColor = vbWhite
        cboGroup3(R).backColor = vbWhite
        cboGroup4(R).backColor = vbWhite
    Next R
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "enableComponents: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub extractCompactJingleCommand()
On Error GoTo ErrorHandler
    
    Dim commandArray() As String
    Dim R As Integer
    
    Dim commandArrayLine() As String
    
    Dim rangePartCommandArray() As String
    Dim orderPartCommandArray() As String
     
    If Len(defCompactJingleCommand) = 0 Then Exit Sub
    
    commandArray() = Split(defCompactJingleCommand, "|")
    
    ' reset insert place
    rangeIndex = 0
    
    If (Not commandArray) = True Then
    
    Else
        For R = 0 To UBound(commandArray)
            
            commandArrayLine() = Split(commandArray(R), "_")
            
            If (Not commandArrayLine) = True Then
            
            Else
                rangePartCommandArray() = Split(commandArrayLine(0), "~")
                orderPartCommandArray() = Split(commandArrayLine(1), "~")
                
                Call extractThisCompactingCommandAndPlace(rangePartCommandArray(0), _
                                                           rangePartCommandArray(1), _
                                                           checkLongNumeric(orderPartCommandArray(0)), _
                                                           checkLongNumeric(orderPartCommandArray(1)), _
                                                           checkLongNumeric(orderPartCommandArray(2)), _
                                                           checkLongNumeric(orderPartCommandArray(3)))
            End If
        Next R
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "extractCompactJingleCommand: " & Err.Number & "  " & Err.Description)
End Sub

Private Function createCompactJingleCommand() As Boolean
On Error GoTo ErrorHandler
    
    Dim R As Integer
    Dim thisCommandLine As String
    
    Dim rangeStart As String
    Dim rangeEnd As String
    
    Dim order1 As Integer
    Dim order2 As Integer
    Dim order3 As Integer
    Dim order4 As Integer
    
    For R = 0 To 9
        rangeStart = cboDispoRangeStart(R).List(cboDispoRangeStart(R).ListIndex)
        rangeStart = Replace$(rangeStart, ":", "")
        
        rangeEnd = cboDispoRangeEnd(R).List(cboDispoRangeEnd(R).ListIndex)
        rangeEnd = Replace$(rangeEnd, ":", "")
        
        order1 = cboGroup1(R).ItemData(cboGroup1(R).ListIndex)
        order2 = cboGroup2(R).ItemData(cboGroup2(R).ListIndex)
        order3 = cboGroup3(R).ItemData(cboGroup3(R).ListIndex)
        order4 = cboGroup4(R).ItemData(cboGroup4(R).ListIndex)
        
        
        ' check, if this line are set or not
        If checkIfAllComponentsAreSet(Len(rangeStart) > 2, Len(rangeEnd) > 2, order1 > 0, order2 > 0, order3 > 0, order4 > 0) = False Then
            createCompactJingleCommand = False
            MsgBox "Ellenõrizze az idõsávokat!", vbCritical, "Kompaktálás"
            Exit Function
        End If
        
        If Len(rangeStart) > 0 Then
            thisCommandLine = thisCommandLine & rangeStart & "~" & rangeEnd & "_" & order1 & "~" & order2 & "~" & order3 & "~" & order4 & "|"
        End If
    Next R
    
    thisCommandLine = Trim$(thisCommandLine)
    If Right$(thisCommandLine, 1) = "|" Then thisCommandLine = Left$(thisCommandLine, Len(thisCommandLine) - 1)
    
    If Len(thisCommandLine) > 0 Then
        defCompactJingleCommand = thisCommandLine
        Call sWriteINI2("Compacting", "OrderCommand", defCompactJingleCommand, defCommonSettingsSelector)
    
        createCompactJingleCommand = True
    Else
        createCompactJingleCommand = False
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createCompactJingleCommand: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function checkIfAllComponentsAreSet(rangeStart As Boolean, rangeEnd As Boolean, order1 As Boolean, order2 As Boolean, order3 As Boolean, order4 As Boolean) As Boolean
On Error GoTo ErrorHandler
    
    If (rangeStart = True And rangeEnd = True And order1 = True And order2 = True And order3 = True And order4 = True) Or _
       (rangeStart = False And rangeEnd = False And order1 = False And order2 = False And order3 = False And order4 = False) Then
       
       checkIfAllComponentsAreSet = True
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkIfAllComponentsAreSet: " & Err.Number & "  " & Err.Description)
End Function

Private Sub extractThisCompactingCommandAndPlace(rangeStart As String, _
                                                 rangeEnd As String, _
                                                 order1 As Integer, _
                                                 order2 As Integer, _
                                                 order3 As Integer, _
                                                 order4 As Integer)
On Error GoTo ErrorHandler
    
    With cboDispoRangeStart(rangeIndex)
        .Locked = False
        .text = Left$(rangeStart, 2) & ":" & Right$(rangeStart, 2)
        .Locked = True
    End With
    
    With cboDispoRangeEnd(rangeIndex)
        .Locked = False
        .text = Left$(rangeEnd, 2) & ":" & Right$(rangeEnd, 2)
        .Locked = True
    End With
    
    cboGroup1(rangeIndex).Locked = False
    Call SelectItemData(cboGroup1(rangeIndex), CLng(order1))
    cboGroup1(rangeIndex).Locked = True
    
    cboGroup2(rangeIndex).Locked = False
    Call SelectItemData(cboGroup2(rangeIndex), CLng(order2))
    cboGroup2(rangeIndex).Locked = True
    
    cboGroup3(rangeIndex).Locked = False
    Call SelectItemData(cboGroup3(rangeIndex), CLng(order3))
    cboGroup3(rangeIndex).Locked = True
    
    cboGroup4(rangeIndex).Locked = False
    Call SelectItemData(cboGroup4(rangeIndex), CLng(order4))
    cboGroup4(rangeIndex).Locked = True
    
    rangeIndex = rangeIndex + 1
                                                     
Exit Sub
ErrorHandler:
    Resume Next
    Call ErrorLogWrite("ERR", "extractThisCompactingCommandAndPlace: " & Err.Number & "  " & Err.Description & Erl)
End Sub

Private Sub btnEdit_Click()
On Error GoTo ErrorHandler
    
    enableComponents
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnEdit_Click: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub btnSave_Click()
On Error GoTo ErrorHandler
    
    setButton btnSave, False, &HC000&
    
    If createCompactJingleCommand = True Then
        Unload Me
        Set frmCompactingOrder = Nothing
    Else
        setButton btnSave, True, &HC000&
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "btnSave_Click: " & Err.Number & "  " & Err.Description)
End Sub

'Private Sub Command1_Click()
'    extractCompactJingleCommand
'End Sub
'
'Private Sub Command2_Click()
'    With callerForm
'        setButton .btnGrouping_CompactingSettings, True, &H80&
'    End With
'End Sub

Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    setButton btnEdit, True, btnEdit.backColor
    setButton btnSave, True, btnSave.backColor
    
    Me.Visible = True
    DoEvents
    
    initRanges
    initGroups
    
    extractCompactJingleCommand
    
    Screen.MousePointer = vbDefault
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Compacting order load: " & Err.Number & "  " & Err.Description)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrorHandler
    
    With callerForm
        setButton .btnGrouping_CompactingSettings, True, &H80&
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Compacting order QueryUnload: " & Err.Number & "  " & Err.Description)
End Sub

'Private Sub Form_Unload(Cancel As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42NetGrouping
'        setButton .btnGrouping_CompactingSettings, True, .btnGrouping_CompactingSettings.backColor
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Compacting order load: " & Err.Number & "  " & Err.Description)
'End Sub
