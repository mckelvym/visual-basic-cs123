VERSION 5.00
Begin VB.Form frmMath 
   Caption         =   "Math Practice"
   ClientHeight    =   5100
   ClientLeft      =   1050
   ClientTop       =   1470
   ClientWidth     =   8190
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5100
   ScaleWidth      =   8190
   Begin VB.OptionButton optLevel2 
      Caption         =   "Level &2   (10-100)"
      Height          =   495
      Left            =   3600
      TabIndex        =   12
      Top             =   3000
      Width           =   1695
   End
   Begin VB.OptionButton optLevel1 
      Caption         =   "Level &1   (1-10)"
      Height          =   495
      Left            =   3600
      TabIndex        =   11
      Top             =   2400
      Width           =   1695
   End
   Begin VB.OptionButton optAdd 
      Caption         =   "&Addition"
      Height          =   495
      Left            =   3600
      TabIndex        =   10
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Frame fraInfo 
      Height          =   1215
      Left            =   5400
      TabIndex        =   5
      Top             =   2760
      Width           =   2415
      Begin VB.Label lblIncorrect 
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
         Left            =   1440
         TabIndex        =   9
         Top             =   480
         Width           =   735
      End
      Begin VB.Label lblCorrect 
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
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Correct:"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   630
      End
      Begin VB.Label Label4 
         Caption         =   "Incorrect:"
         Height          =   240
         Left            =   1440
         TabIndex        =   6
         Top             =   240
         Width           =   750
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   360
      TabIndex        =   2
      Top             =   240
      Width           =   7455
      Begin VB.CommandButton cmdVerify 
         Caption         =   "&Verify Answer"
         Default         =   -1  'True
         Height          =   495
         Left            =   5640
         TabIndex        =   13
         Top             =   840
         Width           =   1215
      End
      Begin VB.TextBox txtAnswer 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3840
         TabIndex        =   0
         Top             =   840
         Width           =   735
      End
      Begin VB.Image imgOperator 
         Height          =   495
         Left            =   1560
         Top             =   840
         Width           =   375
      End
      Begin VB.Label lblNum1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   600
         TabIndex        =   4
         Top             =   840
         Width           =   735
      End
      Begin VB.Label lblNum2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   2160
         TabIndex        =   3
         Top             =   840
         Width           =   735
      End
      Begin VB.Image imgEqual 
         Height          =   480
         Left            =   3120
         Top             =   840
         Width           =   480
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   6600
      TabIndex        =   1
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Image imgMinus 
      Height          =   480
      Left            =   1560
      Picture         =   "T4CASE.frx":0000
      Top             =   4440
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgPlus 
      Height          =   480
      Left            =   960
      Picture         =   "T4CASE.frx":0442
      Top             =   4440
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgHappy 
      Height          =   480
      Left            =   360
      Picture         =   "T4CASE.frx":0884
      Top             =   4440
      Visible         =   0   'False
      Width           =   480
   End
End
Attribute VB_Name = "frmMath"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    End
End Sub

Private Sub Form_Load()
    frmMath.Top = (Screen.Height - frmMath.Height) / 2
    frmMath.Left = (Screen.Width - frmMath.Width) / 2

End Sub


