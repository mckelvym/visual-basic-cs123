VERSION 5.00
Begin VB.Form frmElements 
   Caption         =   "Element Icon Viewer"
   ClientHeight    =   3000
   ClientLeft      =   1320
   ClientTop       =   1575
   ClientWidth     =   6600
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3000
   ScaleWidth      =   6600
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   4920
      TabIndex        =   3
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   4920
      TabIndex        =   2
      Top             =   600
      Width           =   1215
   End
   Begin VB.ListBox lstElements 
      Height          =   1230
      Left            =   360
      TabIndex        =   1
      Top             =   600
      Width           =   2295
   End
   Begin VB.Image imgIcons 
      Height          =   480
      Index           =   4
      Left            =   3000
      Picture         =   "la9.frx":0000
      Top             =   2280
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgIcons 
      Height          =   480
      Index           =   3
      Left            =   2400
      Picture         =   "la9.frx":0442
      Top             =   2280
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgIcons 
      Height          =   480
      Index           =   2
      Left            =   1800
      Picture         =   "la9.frx":0884
      Top             =   2280
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgIcons 
      Height          =   480
      Index           =   1
      Left            =   1080
      Picture         =   "la9.frx":0CC6
      Top             =   2280
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgIcons 
      Height          =   480
      Index           =   0
      Left            =   360
      Picture         =   "la9.frx":1108
      Top             =   2280
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgElement 
      BorderStyle     =   1  'Fixed Single
      Height          =   1215
      Left            =   2880
      Stretch         =   -1  'True
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Elements"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   645
   End
End
Attribute VB_Name = "frmElements"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmElements
End Sub


Private Sub Form_Load()
    frmElements.Top = (Screen.Height - frmElements.Height) / 2
    frmElements.Left = (Screen.Width - frmElements.Width) / 2
End Sub


