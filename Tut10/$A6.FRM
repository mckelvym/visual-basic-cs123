VERSION 5.00
Begin VB.Form frmPoints 
   Caption         =   "Lowest Student Points"
   ClientHeight    =   2400
   ClientLeft      =   1185
   ClientTop       =   1545
   ClientWidth     =   4545
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   4545
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2880
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   2880
      TabIndex        =   1
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "&Find"
      Height          =   495
      Left            =   2880
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lblNumStud 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   1440
      TabIndex        =   6
      Top             =   840
      Width           =   855
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Earned by:"
      Height          =   195
      Left            =   360
      TabIndex        =   5
      Top             =   840
      Width           =   765
   End
   Begin VB.Label lblLowNum 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   1440
      TabIndex        =   4
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Lowest points:"
      Height          =   195
      Left            =   360
      TabIndex        =   3
      Top             =   360
      Width           =   1020
   End
End
Attribute VB_Name = "frmPoints"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmPoints
End Sub

Private Sub cmdPrint_Click()
    PrintForm
End Sub

Private Sub Form_Load()
    frmPoints.Top = (Screen.Height - frmPoints.Height) / 2
    frmPoints.Left = (Screen.Width - frmPoints.Width) / 2
    
End Sub


