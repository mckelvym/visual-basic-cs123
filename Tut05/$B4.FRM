VERSION 5.00
Begin VB.Form frmFaces 
   Caption         =   "Faces"
   ClientHeight    =   2130
   ClientLeft      =   1185
   ClientTop       =   1710
   ClientWidth     =   3990
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2130
   ScaleWidth      =   3990
   Begin VB.Timer tmrFaces2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   1080
      Top             =   1320
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2400
      TabIndex        =   0
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Timer tmrFaces1 
      Interval        =   500
      Left            =   480
      Top             =   1320
   End
   Begin VB.Image imgFace 
      Height          =   480
      Index           =   3
      Left            =   3000
      Picture         =   "lb4.frx":0000
      Top             =   360
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgFace 
      Height          =   480
      Index           =   2
      Left            =   2160
      Picture         =   "lb4.frx":0442
      Top             =   360
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgFace 
      Height          =   480
      Index           =   1
      Left            =   1320
      Picture         =   "lb4.frx":0884
      Top             =   360
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgFace 
      Height          =   480
      Index           =   0
      Left            =   480
      Picture         =   "lb4.frx":0CC6
      Top             =   360
      Visible         =   0   'False
      Width           =   480
   End
End
Attribute VB_Name = "frmFaces"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdExit_Click()
    End
End Sub

Private Sub Form_Load()
    frmFaces.Top = (Screen.Height - frmFaces.Height) / 2
    frmFaces.Left = (Screen.Width - frmFaces.Width) / 2
End Sub


