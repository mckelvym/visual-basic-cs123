VERSION 5.00
Begin VB.Form frmDebug2 
   Caption         =   "Debugging Exercise 2"
   ClientHeight    =   1920
   ClientLeft      =   1215
   ClientTop       =   1650
   ClientWidth     =   3510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   1920
   ScaleWidth      =   3510
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   1800
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtSecond 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtFirst 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "frmDebug2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
    Unload frmDebug2
End Sub


Private Sub Form_Load()
    frmDebug2.Top = (Screen.Height - frmDebug2.Height) / 2
    frmDebug2.Left = (Screen.Width - frmDebug2.Width) / 2
End Sub


Private Sub txtFirst_KeyPress(KeyAscii As Integer)
    Const conEnter As Integer = 12
    If KeyAscii = conEnter Then
        txtSecond.SetFocus
    End If
End Sub


Private Sub txtSecond_Change()
    Const conEnter As Integer = 13
    If KeyAscii = conEnter Then
        cmdExit.SetFocus
    End If
End Sub

