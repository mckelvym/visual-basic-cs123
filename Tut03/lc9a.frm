VERSION 5.00
Begin VB.Form frmCopyright 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   0  'None
   Caption         =   "Interlocking Software Company"
   ClientHeight    =   5115
   ClientLeft      =   1275
   ClientTop       =   1515
   ClientWidth     =   6945
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MousePointer    =   13  'Arrow and Hourglass
   ScaleHeight     =   5115
   ScaleWidth      =   6945
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdNext 
      Caption         =   "&Next"
      Height          =   495
      Left            =   5280
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.Timer tmrCopy 
      Interval        =   5000
      Left            =   240
      Top             =   840
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   6615
      Begin VB.Image imgLogo 
         Height          =   3570
         Left            =   240
         Picture         =   "lc9a.frx":0000
         Stretch         =   -1  'True
         Top             =   480
         Width           =   3675
      End
   End
End
Attribute VB_Name = "frmCopyright"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdNext_Click()
    frmMain.Show
    Unload frmCopyright
End Sub

Private Sub Form_Load()
    frmCopyright.Left = (Screen.Width - frmCopyright.Width) / 2
    frmCopyright.Top = (Screen.Height - frmCopyright.Height) / 2
End Sub


Private Sub tmrCopy_Timer()

End Sub


