VERSION 5.00
Begin VB.Form frmBonus 
   Caption         =   "Resume Example 1"
   ClientHeight    =   1815
   ClientLeft      =   1635
   ClientTop       =   1590
   ClientWidth     =   3435
   LinkTopic       =   "Form1"
   ScaleHeight     =   1815
   ScaleWidth      =   3435
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   1800
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdCalc 
      Caption         =   "&Calculate"
      Height          =   495
      Left            =   1800
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lblBonus 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   360
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Bonus:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "frmBonus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCalc_Click()
    Dim intSales As Integer, sngBonus As Single, intTemp As Integer
    intSales = Val(InputBox("Enter the sales:", "Entry"))
    sngBonus = intSales * 0.1
    lblBonus.Caption = Format(sngBonus, "currency")
   
End Sub

Private Sub cmdExit_Click()
    Unload frmBonus
End Sub


Private Sub Form_Load()
    frmBonus.Left = (Screen.Width - frmBonus.Width) / 2
    frmBonus.Top = (Screen.Height - frmBonus.Height) / 2
End Sub


