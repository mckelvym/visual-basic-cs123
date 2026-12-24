VERSION 5.00
Begin VB.Form frmMath 
   Caption         =   "Math Practice"
   ClientHeight    =   4425
   ClientLeft      =   1050
   ClientTop       =   1470
   ClientWidth     =   8190
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4425
   ScaleWidth      =   8190
   Begin VB.Frame Frame2 
      Caption         =   "Levels"
      Height          =   1575
      Left            =   360
      TabIndex        =   8
      Top             =   2400
      Width           =   1935
      Begin VB.OptionButton optLevel1 
         Caption         =   "Level &1   (1-10)"
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton optLevel2 
         Caption         =   "Level &2   (10-100)"
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   360
      TabIndex        =   5
      Top             =   240
      Width           =   7455
      Begin VB.CommandButton cmdVerify 
         Caption         =   "&Verify Answer"
         Default         =   -1  'True
         Height          =   495
         Left            =   5640
         TabIndex        =   1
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
      Begin VB.Image imgIcon 
         BorderStyle     =   1  'Fixed Single
         Height          =   495
         Left            =   4800
         Top             =   840
         Width           =   615
      End
      Begin VB.Image imgOperator 
         Height          =   480
         Left            =   1560
         Picture         =   "lc11.frx":0000
         Top             =   840
         Width           =   480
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
         TabIndex        =   7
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
         TabIndex        =   6
         Top             =   840
         Width           =   735
      End
      Begin VB.Image imgEqual 
         Height          =   480
         Left            =   3120
         Picture         =   "lc11.frx":0442
         Top             =   840
         Width           =   480
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   6600
      TabIndex        =   4
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Image imgHappy 
      Height          =   480
      Left            =   2640
      Picture         =   "lc11.frx":0884
      Top             =   3480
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

Private Sub cmdVerify_Click()
    Const conBtns As String = vbOKOnly + vbInformation + vbDefaultButton1 + vbApplicationModal
    Dim intUserAnswer As Integer, intCorrectAnswer As Integer, intRetVal As Integer
    Dim intNum1 As Integer, intNum2 As Integer
    intNum1 = Val(lblNum1.Caption)
    intNum2 = Val(lblNum2.Caption)
    intUserAnswer = Val(txtAnswer.Text)
    intCorrectAnswer = intNum1 + intNum2
    Select Case intUserAnswer
        Case Is = intCorrectAnswer
            imgIcon.Picture = imgHappy.Picture
            txtAnswer.Text = ""
            '<enter the appropriate Call statement(s) here>
        Case Else
            imgIcon.Picture = LoadPicture()
            intRetVal = MsgBox("Try again.", conBtns, "Math Application")
            txtAnswer.SelStart = 0
            txtAnswer.SelLength = Len(txtAnswer.Text)
        End Select
        txtAnswer.SetFocus
End Sub
Private Sub Form_Load()
    frmMath.Top = (Screen.Height - frmMath.Height) / 2
    frmMath.Left = (Screen.Width - frmMath.Width) / 2
    optLevel1.Value = True
End Sub

Private Sub txtAnswer_GotFocus()
    txtAnswer.SelStart = 0
    txtAnswer.SelLength = Len(txtAnswer.Text)
    
End Sub


