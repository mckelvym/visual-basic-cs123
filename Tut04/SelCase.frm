VERSION 5.00
Begin VB.Form frmSelCase 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Select Case Examples"
   ClientHeight    =   3345
   ClientLeft      =   1155
   ClientTop       =   1635
   ClientWidth     =   6825
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3345
   ScaleWidth      =   6825
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H80000008&
      Height          =   1335
      Left            =   360
      TabIndex        =   8
      Top             =   1560
      Width           =   6015
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "E&xit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4680
         TabIndex        =   6
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdExam1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Example &1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   360
         TabIndex        =   2
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdExam2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Example &2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   1440
         TabIndex        =   3
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdExam3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Example &3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   2520
         TabIndex        =   4
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton cmdClear 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "&Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3600
         TabIndex        =   5
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.TextBox txtInput 
      BackColor       =   &H00FFFFFF&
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
      Left            =   2160
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&Enter data:"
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
      Height          =   240
      Left            =   1125
      TabIndex        =   0
      Top             =   360
      Width           =   960
   End
   Begin VB.Label lblMessage 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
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
      Left            =   3525
      TabIndex        =   7
      Top             =   360
      Width           =   2175
   End
End
Attribute VB_Name = "frmSelCase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClear_Click()
    lblMessage.Caption = ""
    txtInput.Text = ""
    txtInput.SetFocus
End Sub


Private Sub cmdExam2_Click()
    Dim intRegistered As Integer
    intRegistered = Val(txtInput.Text)
    Select Case intRegistered
        Case 1 To 4
            lblMessage.Caption = Format(intRegistered * 100, "Currency")
        Case 5 To 10
            lblMessage.Caption = Format(intRegistered * 80, "Currency")
        Case Else
            lblMessage.Caption = Format(intRegistered * 60, "Currency")
    End Select

End Sub


Private Sub cmdExam3_Click()
    Dim intRegistered As Integer
    intRegistered = Val(txtInput.Text)
    Select Case intRegistered
        Case 1 To 4
            lblMessage.Caption = Format(intRegistered * 100, "Currency")
        Case 5 To 10
            lblMessage.Caption = Format(intRegistered * 80, "Currency")
        Case Is > 10
            lblMessage.Caption = Format(intRegistered * 60, "Currency")
        Case Else
            lblMessage.Caption = "Incorrect Data"
    End Select

End Sub


Private Sub cmdExam1_Click()
    Select Case UCase(txtInput.Text)
        Case "A"
            lblMessage.Caption = "Excellent"
        Case "B"
            lblMessage.Caption = "Above Average"
        Case "C"
            lblMessage.Caption = "Average"
        Case "D", "F"
            lblMessage.Caption = "Below Average"
        Case "I"
            lblMessage.Caption = "Incomplete"
        Case "W"
            lblMessage.Caption = "Withdrawal"
        Case Else
            lblMessage.Caption = "Incorrect Grade"
    End Select
End Sub






Private Sub cmdExit_Click()
    End
End Sub

Private Sub Form_Load()
    frmSelCase.Top = (Screen.Height - frmSelCase.Height) / 2
    frmSelCase.Left = (Screen.Width - frmSelCase.Width) / 2
End Sub


