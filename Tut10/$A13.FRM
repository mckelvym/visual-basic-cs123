VERSION 5.00
Begin VB.Form frmSales 
   Caption         =   "M & J Sales"
   ClientHeight    =   1815
   ClientLeft      =   1185
   ClientTop       =   1545
   ClientWidth     =   4875
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   1815
   ScaleWidth      =   4875
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3240
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtBonus 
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
      Left            =   1800
      TabIndex        =   1
      Top             =   960
      Width           =   735
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print Report"
      Default         =   -1  'True
      Height          =   495
      Left            =   3240
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Bonus Calculator"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   360
      TabIndex        =   4
      Top             =   240
      Width           =   2130
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Bonus percentage:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   960
      Width           =   1350
   End
End
Attribute VB_Name = "frmSales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmSales
End Sub

Private Sub Form_Load()
    frmSales.Left = (Screen.Width - frmSales.Width) / 2
    frmSales.Top = (Screen.Height - frmSales.Height) / 2
    
End Sub


Private Sub txtBonus_GotFocus()
    txtBonus.SelStart = 0
    txtBonus.SelLength = Len(txtBonus.Text)
End Sub


