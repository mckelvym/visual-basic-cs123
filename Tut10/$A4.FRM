VERSION 5.00
Begin VB.Form frmStates 
   Caption         =   "States and Capitals"
   ClientHeight    =   2445
   ClientLeft      =   2325
   ClientTop       =   1875
   ClientWidth     =   4920
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   4920
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   1253
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2573
      TabIndex        =   3
      Top             =   1560
      Width           =   1095
   End
   Begin VB.ListBox lstState 
      Height          =   645
      Left            =   360
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   600
      Width           =   2055
   End
   Begin VB.Label lblCapital 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   465
      Left            =   2520
      TabIndex        =   5
      Top             =   600
      Width           =   1995
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Capital:"
      Height          =   195
      Left            =   2520
      TabIndex        =   4
      Top             =   360
      Width           =   525
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&State:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   420
   End
End
Attribute VB_Name = "frmStates"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmStates
End Sub

Private Sub cmdPrint_Click()
    PrintForm
End Sub


Private Sub Form_Load()
    frmStates.Left = (Screen.Width - frmStates.Width) / 2
    frmStates.Top = (Screen.Height - frmStates.Height) / 2
    
End Sub


