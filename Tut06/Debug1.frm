VERSION 5.00
Begin VB.Form frmDebug1 
   Caption         =   "Debugging Example 1"
   ClientHeight    =   2790
   ClientLeft      =   1140
   ClientTop       =   1515
   ClientWidth     =   4485
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2790
   ScaleWidth      =   4485
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2880
      TabIndex        =   4
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton cmd8 
      Caption         =   "&8% Increase"
      Height          =   495
      Left            =   2880
      TabIndex        =   3
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton cmd5 
      Caption         =   "&5% Increase"
      Height          =   495
      Left            =   2880
      TabIndex        =   2
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox txtOld 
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
      Left            =   1200
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label lblNew 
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
      Left            =   1200
      TabIndex        =   6
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "New price:"
      Height          =   195
      Left            =   360
      TabIndex        =   5
      Top             =   1080
      Width           =   765
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Old price:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   675
   End
End
Attribute VB_Name = "frmDebug1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmd5_Click()
    Dim sgOldPrice As Single, sgNewPrice As Single
    sgOldPrice = Val(Text1.Text)
    sgNewPrice = sgOldPrice + sgOldPrice * 0.05
    Label3.Caption = Format(sgNewPrice, "standard")
End Sub


Private Sub cmd8_Click()
    Dim sgOldPrice As Single, sgNewPrice As Single
    sgOldPrice = Val(Text1.Text)
    sgNewPrice = sgOldPrice + sgOldPrice * 0.08
    Label3.Caption = Format(sgNewPrice, "standard")
End Sub


Private Sub cmdExit_Click()
    Unload frmDebug1
End Sub

Private Sub Form_Load()
    frmDebug1.Top = (Screen.Height - frmDebug1.Height) / 2
    frmDebug1.Left = (Screen.Width - frmDebug1.Width) / 2
End Sub


