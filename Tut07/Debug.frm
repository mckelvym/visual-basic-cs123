VERSION 5.00
Begin VB.Form frmDivide 
   Caption         =   "Debugging Exercise"
   ClientHeight    =   2445
   ClientLeft      =   1830
   ClientTop       =   1995
   ClientWidth     =   4350
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2445
   ScaleWidth      =   4350
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2760
      TabIndex        =   5
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdDivide 
      Caption         =   "&Divide"
      Default         =   -1  'True
      Height          =   495
      Left            =   2760
      TabIndex        =   4
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtNum2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtNum1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lblQuotient 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1200
      TabIndex        =   7
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Quotient:"
      Height          =   195
      Left            =   360
      TabIndex        =   6
      Top             =   1680
      Width           =   645
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Number &2:"
      Height          =   195
      Left            =   360
      TabIndex        =   2
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Number &1:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   735
   End
End
Attribute VB_Name = "frmDivide"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdDivide_Click()
    Dim sngNum1 As Single, sngNum2 As Single
    sngNum1 = Val(txtNum1.Text)
    sngNum2 = Val(txtNum2.Text)
    lblQuotient.Caption = sngNum1 / sngNum2
End Sub


Private Sub cmdExit_Click()
    Unload frmDivide
End Sub

Private Sub Form_Load()
    frmDivide.Left = (Screen.Width - frmDivide.Width) / 2
    frmDivide.Top = (Screen.Height - frmDivide.Height) / 2
End Sub


