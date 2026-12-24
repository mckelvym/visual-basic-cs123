VERSION 5.00
Begin VB.Form frmAbc 
   Caption         =   "ABC Corporation"
   ClientHeight    =   4455
   ClientLeft      =   1140
   ClientTop       =   1665
   ClientWidth     =   6510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4455
   ScaleWidth      =   6510
   Begin VB.CommandButton cmdRemove 
      Caption         =   "Re&move"
      Height          =   495
      Left            =   3720
      TabIndex        =   6
      Top             =   3480
      Width           =   975
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   4800
      TabIndex        =   7
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdReactivate 
      Caption         =   "&Reactivate"
      Height          =   495
      Left            =   2640
      TabIndex        =   5
      Top             =   3480
      Width           =   975
   End
   Begin VB.CommandButton cmdInactive 
      Caption         =   "Send to &Inactive"
      Height          =   495
      Left            =   480
      TabIndex        =   4
      Top             =   3480
      Width           =   2055
   End
   Begin VB.ListBox lstInactive 
      Height          =   2790
      Left            =   2640
      TabIndex        =   3
      Top             =   600
      Width           =   2055
   End
   Begin VB.ListBox lstActive 
      Height          =   2790
      Left            =   480
      TabIndex        =   1
      Top             =   600
      Width           =   2055
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "I&nactive:"
      Height          =   195
      Left            =   2640
      TabIndex        =   2
      Top             =   360
      Width           =   690
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "&Active:"
      Height          =   195
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   570
   End
End
Attribute VB_Name = "frmAbc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
    Unload frmAbc
End Sub

Private Sub Form_Load()
    frmAbc.Top = (Screen.Height - frmAbc.Height) / 2
    frmAbc.Left = (Screen.Width - frmAbc.Width) / 2
End Sub


