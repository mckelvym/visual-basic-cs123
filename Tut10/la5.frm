VERSION 5.00
Begin VB.Form frmEmploy 
   Caption         =   "Employees"
   ClientHeight    =   2445
   ClientLeft      =   2325
   ClientTop       =   1875
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   4455
   Begin VB.CommandButton cmdFind 
      Caption         =   "&Find"
      Height          =   495
      Left            =   360
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtNum 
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
      Left            =   750
      TabIndex        =   1
      Top             =   600
      Width           =   735
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   1680
      TabIndex        =   3
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3000
      TabIndex        =   4
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label lblName 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   1710
      TabIndex        =   6
      Top             =   600
      Width           =   1995
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Name:"
      Height          =   195
      Left            =   1710
      TabIndex        =   5
      Top             =   360
      Width           =   465
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Number:"
      Height          =   195
      Left            =   750
      TabIndex        =   0
      Top             =   360
      Width           =   600
   End
End
Attribute VB_Name = "frmEmploy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmEmploy
End Sub

Private Sub cmdPrint_Click()
    PrintForm
End Sub


Private Sub Form_Load()
    frmEmploy.Left = (Screen.Width - frmEmploy.Width) / 2
    frmEmploy.Top = (Screen.Height - frmEmploy.Height) / 2
    
End Sub


Private Sub txtNum_GotFocus()
    txtNum.SelStart = 0
    txtNum.SelLength = Len(txtNum.Text)
End Sub


