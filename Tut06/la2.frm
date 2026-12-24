VERSION 5.00
Begin VB.Form frmConsolid 
   Caption         =   "Consolidated Advertising"
   ClientHeight    =   2460
   ClientLeft      =   1230
   ClientTop       =   1680
   ClientWidth     =   4605
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   4605
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print Records"
      Height          =   495
      Left            =   2520
      TabIndex        =   5
      Top             =   960
      Width           =   1695
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2520
      TabIndex        =   6
      Top             =   1560
      Width           =   1695
   End
   Begin VB.CommandButton cmdWrite 
      Caption         =   "&Write Record"
      Height          =   495
      Left            =   2520
      TabIndex        =   4
      Top             =   360
      Width           =   1695
   End
   Begin VB.TextBox txtZip 
      Height          =   285
      Left            =   360
      TabIndex        =   3
      Top             =   1200
      Width           =   975
   End
   Begin VB.TextBox txtCity 
      Height          =   285
      Left            =   360
      TabIndex        =   1
      Top             =   600
      Width           =   1815
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Zip:"
      Height          =   195
      Left            =   360
      TabIndex        =   2
      Top             =   960
      Width           =   270
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "&City:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   300
   End
End
Attribute VB_Name = "frmConsolid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
    Unload frmConsolid
End Sub


Private Sub Form_Load()
    frmConsolid.Top = (Screen.Height - frmConsolid.Height) / 2
    frmConsolid.Left = (Screen.Width - frmConsolid.Width) / 2
End Sub


