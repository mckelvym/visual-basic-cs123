VERSION 5.00
Begin VB.Form frmGrade 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Grade Calculator"
   ClientHeight    =   4620
   ClientLeft      =   1320
   ClientTop       =   1485
   ClientWidth     =   5820
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4620
   ScaleWidth      =   5820
   Begin VB.TextBox txtName 
      Height          =   375
      Left            =   960
      TabIndex        =   1
      Top             =   360
      Width           =   2415
   End
   Begin VB.CheckBox Check5 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Final"
      Height          =   375
      Left            =   3600
      TabIndex        =   6
      Top             =   2040
      Width           =   975
   End
   Begin VB.CheckBox Check4 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Midterm"
      Height          =   375
      Left            =   3600
      TabIndex        =   5
      Top             =   1440
      Width           =   975
   End
   Begin VB.CheckBox Check3 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Project &3"
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   2640
      Width           =   975
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Project &2"
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   2040
      Width           =   975
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Project &1"
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   1440
      Width           =   975
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   2190
      TabIndex        =   8
      Top             =   3720
      Width           =   1455
   End
   Begin VB.CommandButton cmdDisplay 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "&Display Grade"
      Default         =   -1  'True
      Height          =   495
      Left            =   630
      TabIndex        =   7
      Top             =   3720
      Width           =   1455
   End
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3750
      TabIndex        =   9
      Top             =   3720
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "&Name:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   465
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "50 points"
      Height          =   195
      Left            =   4680
      TabIndex        =   13
      Top             =   1080
      Width           =   645
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "10 points"
      Height          =   195
      Left            =   1440
      TabIndex        =   12
      Top             =   1080
      Width           =   645
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Grade:"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   3600
      TabIndex        =   11
      Top             =   2640
      Width           =   480
   End
   Begin VB.Label lblGrade 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   4200
      TabIndex        =   10
      Top             =   2640
      Width           =   1215
   End
End
Attribute VB_Name = "frmGrade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    End
End Sub

Private Sub cmdPrint_Click()
    PrintForm
End Sub

Private Sub Form_Load()
    frmGrade.Top = (Screen.Height - frmGrade.Height) / 2
    frmGrade.Left = (Screen.Width - frmGrade.Width) / 2
End Sub


