VERSION 5.00
Begin VB.Form frmRand 
   Caption         =   "Random Access File Example"
   ClientHeight    =   3360
   ClientLeft      =   1140
   ClientTop       =   1515
   ClientWidth     =   6165
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3360
   ScaleWidth      =   6165
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   4440
      TabIndex        =   9
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CommandButton cmdInit 
      Caption         =   "Initiali&ze"
      Height          =   495
      Left            =   4440
      TabIndex        =   8
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdDisplay 
      Caption         =   "&Display Item"
      Height          =   495
      Left            =   4440
      TabIndex        =   7
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton cmdEnter 
      Caption         =   "&Enter Item"
      Default         =   -1  'True
      Height          =   495
      Left            =   4440
      TabIndex        =   6
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox txtPrice 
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
      TabIndex        =   5
      Top             =   1680
      Width           =   2415
   End
   Begin VB.TextBox txtName 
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
      TabIndex        =   3
      Top             =   1080
      Width           =   2415
   End
   Begin VB.TextBox txtNum 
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
      TabIndex        =   1
      Top             =   480
      Width           =   2415
   End
   Begin VB.Label Label3 
      Caption         =   "&Price:"
      Height          =   195
      Left            =   480
      TabIndex        =   4
      Top             =   1680
      Width           =   405
   End
   Begin VB.Label Label2 
      Caption         =   "&Name:"
      Height          =   195
      Left            =   480
      TabIndex        =   2
      Top             =   1080
      Width           =   465
   End
   Begin VB.Label Label1 
      Caption         =   "&Item number:"
      Height          =   195
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   915
   End
End
Attribute VB_Name = "frmRand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdDisplay_Click()
    Const conMsg As String = "Incorrect item number."
    Const conBtns As Integer = vbOKOnly + vbInformation _
                + vbDefaultButton1 + vbApplicationModal
    Dim intUserResponse As Integer, intItemNum As Integer, udtItemRec As ItemStruc
    intItemNum = Val(txtNum.Text)
    If intItemNum > 0 Then
        
    Else
        intUserResponse = MsgBox(conMsg, conBtns, "Random")
    End If
    txtNum.SetFocus
End Sub


Private Sub cmdEnter_Click()
    Const conMsg As String = "Incorrect item number."
    Const conBtns As Integer = vbOKOnly + vbInformation _
                + vbDefaultButton1 + vbApplicationModal
    Dim intAnswer As Integer
        
End Sub


Private Sub cmdInit_Click()
    Const conMsg As String = "Do you want to initialize the file?"
    Const conBtns1 As Integer = vbYesNo + vbExclamation _
                    + vbDefaultButton2 + vbApplicationModal
    Const conBtns2 As Integer = vbOKOnly + vbInformation _
                    + vbDefaultButton1 + vbApplicationModal
    Dim intUserResponse As Integer, intItemNum As Integer, udtItemRec As ItemStruc
    udtItemRec.strName = Space(7)
    udtItemRec.intPrice = 0
    intUserResponse = MsgBox(conMsg, conBtns1, "Random")
    If intUserResponse = vbYes Then
        For intItemNum = 1 To 10
            Put #1, intItemNum, udtItemRec
        Next intItemNum
        intUserResponse = MsgBox("File was initialized.", conBtns2, "Random")
    Else
        intUserResponse = MsgBox("File was not initialized.", conBtns2, "Random")
    End If
    txtNum.SetFocus
End Sub

Private Sub Form_Load()
    frmRand.Top = (Screen.Height - frmRand.Height) / 2
    frmRand.Left = (Screen.Width - frmRand.Width) / 2
    
End Sub

Private Sub txtName_GotFocus()
   txtName.SelStart = 0
   txtName.SelLength = Len(txtName.Text)
End Sub
Private Sub txtNum_GotFocus()
    txtNum.SelStart = 0
    txtNum.SelLength = Len(txtNum.Text)
End Sub
Private Sub txtPrice_GotFocus()
   txtPrice.SelStart = 0
   txtPrice.SelLength = Len(txtPrice.Text)
End Sub

