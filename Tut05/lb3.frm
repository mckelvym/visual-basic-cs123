VERSION 5.00
Begin VB.Form frmImages 
   Caption         =   "Images"
   ClientHeight    =   2445
   ClientLeft      =   2760
   ClientTop       =   2115
   ClientWidth     =   2940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   2940
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   1320
      TabIndex        =   1
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label lblWord 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1320
      TabIndex        =   0
      Top             =   480
      Width           =   1215
   End
   Begin VB.Image Image3 
      Height          =   480
      Left            =   360
      Picture         =   "lb3.frx":0000
      Top             =   1560
      Width           =   480
   End
   Begin VB.Image Image2 
      Height          =   480
      Left            =   360
      Picture         =   "lb3.frx":0442
      Top             =   960
      Width           =   480
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   360
      Picture         =   "lb3.frx":0884
      Top             =   360
      Width           =   480
   End
End
Attribute VB_Name = "frmImages"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub cmdExit_Click()
    End
End Sub

Private Sub Form_Load()
    frmImages.Top = (Screen.Height - frmImages.Height) / 2
    frmImages.Left = (Screen.Width - frmImages.Width) / 2
End Sub


