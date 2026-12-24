VERSION 5.00
Begin VB.Form frmLb1 
   Caption         =   "ByRef and ByVal Example"
   ClientHeight    =   2475
   ClientLeft      =   1155
   ClientTop       =   1545
   ClientWidth     =   3870
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2475
   ScaleWidth      =   3870
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDisplay 
      Caption         =   "&Display"
      Height          =   495
      Left            =   2280
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2280
      TabIndex        =   1
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Contents of intNumber:"
      Height          =   195
      Left            =   360
      TabIndex        =   5
      Top             =   1320
      Width           =   1620
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Contents of intNum:"
      Height          =   195
      Left            =   360
      TabIndex        =   4
      Top             =   360
      Width           =   1395
   End
   Begin VB.Label lblNum 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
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
      TabIndex        =   3
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label lblNumber 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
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
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
End
Attribute VB_Name = "frmLb1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdDisplay_Click()
    Dim intNumber As Integer
    intNumber = 10
    Call DoubleNumber(intNumber)
    lblNumber.Caption = intNumber
End Sub


Private Sub cmdExit_Click()
    Unload frmLb1
End Sub


Private Sub DoubleNumber(intNum As Integer)
    intNum = intNum * 2
    lblNum.Caption = intNum
End Sub

Private Sub Form_Load()
    frmLb1.Top = (Screen.Height - frmLb1.Height) / 2
    frmLb1.Left = (Screen.Width - frmLb1.Width) / 2
End Sub


