VERSION 5.00
Begin VB.Form frmStudent 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Student Information"
   ClientHeight    =   2520
   ClientLeft      =   1140
   ClientTop       =   1515
   ClientWidth     =   4920
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2520
   ScaleWidth      =   4920
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdReturn 
      Caption         =   "Return to &Main"
      Height          =   495
      Left            =   3240
      TabIndex        =   6
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "&Remove"
      Height          =   495
      Left            =   3240
      TabIndex        =   5
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdEnter 
      Caption         =   "&Enter"
      Height          =   495
      Left            =   3240
      TabIndex        =   4
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtGrade 
      Height          =   495
      Left            =   1560
      TabIndex        =   3
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtName 
      Height          =   495
      Left            =   1560
      TabIndex        =   1
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label lblNum 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1560
      TabIndex        =   8
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "&Grade"
      Height          =   195
      Left            =   480
      TabIndex        =   2
      Top             =   1560
      Width           =   435
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "&Student name:"
      Height          =   195
      Left            =   480
      TabIndex        =   0
      Top             =   960
      Width           =   1035
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Desk number:"
      Height          =   195
      Left            =   480
      TabIndex        =   7
      Top             =   360
      Width           =   990
   End
End
Attribute VB_Name = "frmStudent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    frmStudent.Top = (Screen.Height - frmStudent.Height) / 2
    frmStudent.Left = (Screen.Width - frmStudent.Width) / 2
End Sub


