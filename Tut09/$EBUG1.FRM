VERSION 5.00
Begin VB.Form frmCalc 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Debugging Exercise 1"
   ClientHeight    =   1890
   ClientLeft      =   1155
   ClientTop       =   1545
   ClientWidth     =   3345
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   3345
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   1800
      TabIndex        =   2
      Top             =   960
      Width           =   1095
   End
   Begin VB.CommandButton cmdCalc 
      Caption         =   "&Calculate"
      Height          =   495
      Left            =   1800
      TabIndex        =   0
      Top             =   360
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Answer:"
      Height          =   195
      Left            =   360
      TabIndex        =   3
      Top             =   360
      Width           =   570
   End
   Begin VB.Label lblAnswer 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Left            =   360
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "frmCalc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCalc_Click()
    Dim intNum As Integer, intSum As Integer, sngAvg As Single
    For intNum = 1 To 4
        intSum = intSum + intNum
    Next intNum
    sngAvg = intSum / intNum
    lblAnswer.Caption = sngAvg * 2
End Sub

Private Sub cmdExit_Click()
    Unload frmCalc
End Sub


Private Sub Form_Load()
    frmCalc.Top = (Screen.Height - frmCalc.Height) / 2
    frmCalc.Left = (Screen.Width - frmCalc.Width) / 2
End Sub


