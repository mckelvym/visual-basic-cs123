VERSION 5.00
Begin VB.Form frmIf 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "If...Then...Else Examples"
   ClientHeight    =   4860
   ClientLeft      =   1305
   ClientTop       =   1515
   ClientWidth     =   5310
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
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4860
   ScaleWidth      =   5310
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "E&xit"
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
      Left            =   3720
      TabIndex        =   8
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton cmdClear 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "C&lear"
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
      Left            =   3720
      TabIndex        =   7
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton cmdExam5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Example &5"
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
      Left            =   3720
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton cmdExam4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Example &4"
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
      Left            =   3720
      TabIndex        =   5
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton cmdExam3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Example &3"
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
      Left            =   3720
      TabIndex        =   4
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdExam2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Example &2"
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
      Left            =   3720
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdExam1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Example &1"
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
      Left            =   3720
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtData 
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
      Left            =   1800
      TabIndex        =   1
      Top             =   1590
      Width           =   1095
   End
   Begin VB.Label lblMsg 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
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
      Height          =   855
      Left            =   360
      TabIndex        =   9
      Top             =   2280
      Width           =   3015
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&Enter data here:"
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
      Left            =   360
      TabIndex        =   0
      Top             =   1590
      Width           =   1410
   End
End
Attribute VB_Name = "frmIf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdClear_Click()
    lblMsg.Caption = ""
    txtData.Text = ""
    txtData.SetFocus
End Sub


Private Sub cmdExam2_Click()
    If Val(txtData.Text) < 0 Then
        lblMsg.Caption = "Withdrawal"
    Else
        lblMsg.Caption = "Deposit"
    End If
    
End Sub

Private Sub cmdExam3_Click()
    If Val(txtData.Text) >= 1500 And Val(txtData.Text) < 3000 Then
        lblMsg.Caption = "In-range"
    Else
        lblMsg.Caption = "Out-of-range"
    End If
    
End Sub

Private Sub cmdExam4_Click()
    If txtData.Text = "P" Then
        lblMsg.Caption = "Pass"
    Else
        lblMsg.Caption = "Fail"
    End If
    
End Sub


Private Sub cmdExam5_Click()
    Dim strRegistered As String
    
    If Val(txtData.Text) < 18 Then  'verify age
        lblMsg.Caption = "You are too young to vote."
    Else                            'verify registration
        strRegistered = InputBox("Are you registered to vote?", "Registered")
        If UCase(strRegistered) = "Y" Then
            lblMsg.Caption = "You can vote."
        Else
            lblMsg.Caption = "You need to register before you can vote."
        End If
    End If
    
End Sub


Private Sub cmdExit_Click()
    End
End Sub

Private Sub Form_Load()
    frmIf.Top = (Screen.Height - frmIf.Height) / 2
    frmIf.Left = (Screen.Width - frmIf.Width) / 2
    
End Sub

