VERSION 5.00
Begin VB.Form frmName 
   Caption         =   "Default and Cancel Properties"
   ClientHeight    =   2325
   ClientLeft      =   2295
   ClientTop       =   2115
   ClientWidth     =   3795
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2325
   ScaleWidth      =   3795
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2160
      TabIndex        =   4
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton cmdUndo 
      Caption         =   "&Undo Clear"
      Height          =   495
      Left            =   2160
      TabIndex        =   3
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "&Clear"
      Default         =   -1  'True
      Height          =   495
      Left            =   2160
      TabIndex        =   2
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox txtName 
      Height          =   495
      Left            =   360
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Name:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   465
   End
End
Attribute VB_Name = "frmName"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strName As String


Private Sub cmdClear_Click()
    strName = txtName.Text
    txtName.Text = ""
    txtName.SetFocus
End Sub

Private Sub cmdExit_Click()
    End
End Sub


Private Sub cmdUndo_Click()
    txtName.Text = strName
End Sub


Private Sub Form_Load()
    frmName.Left = (Screen.Width - frmName.Width) / 2
    frmName.Top = (Screen.Height - frmName.Height) / 2
End Sub


