VERSION 5.00
Begin VB.Form frmSweatshirts 
   Caption         =   "Environmental Sweatshirts"
   ClientHeight    =   2460
   ClientLeft      =   1410
   ClientTop       =   1530
   ClientWidth     =   5625
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2460
   ScaleWidth      =   5625
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3960
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdDisplay 
      Caption         =   "&Display"
      Default         =   -1  'True
      Height          =   495
      Left            =   3960
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtCode 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2040
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin VB.Image imgSun 
      Height          =   480
      Left            =   5040
      Picture         =   "LftRgt.frx":0000
      Top             =   1680
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgSnow 
      Height          =   480
      Left            =   4440
      Picture         =   "LftRgt.frx":0442
      Top             =   1680
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgEarth 
      Height          =   480
      Left            =   3840
      Picture         =   "LftRgt.frx":0884
      Top             =   1680
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Size:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2040
      TabIndex        =   6
      Top             =   1200
      Width           =   525
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Design:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   360
      TabIndex        =   5
      Top             =   1200
      Width           =   810
   End
   Begin VB.Label lblSize 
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
      Left            =   2040
      TabIndex        =   4
      Top             =   1560
      Width           =   855
   End
   Begin VB.Image imgDesign 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   495
      Left            =   360
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   855
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "&Product code:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   1590
   End
End
Attribute VB_Name = "frmSweatshirts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdDisplay_Click()
    Const conBtns As Integer = vbOKOnly + vbInformation + vbDefaultButton1 + vbApplicationModal
    Const conMsg1 As String = "The first 3 characters must be 100, 200, or 300."
    Const conMsg2 As String = "The last 2 characters must be XS, SM, MD, LG, XL."
    Dim strDesign As String, strSize As String, intRetVal As Integer
    strDesign = Left(txtCode.Text, 3)           'assign leftmost 3 characters
    strSize = UCase(Right(txtCode.Text, 2))     'assign rightmost 2 characters
    Select Case strDesign                       'determine appropriate picture
        Case "100"
            imgDesign.Picture = imgEarth.Picture
        Case "200"
            imgDesign.Picture = imgSnow.Picture
        Case "300"
            imgDesign.Picture = imgSun.Picture
        Case Else
            intRetVal = MsgBox(conMsg1, conBtns, "Design Error")
    End Select
    Select Case strSize                         'determine shirt size
        Case "XS", "SM", "MD", "LG", "XL"
            lblSize.Caption = strSize
        Case Else
            intRetVal = MsgBox(conMsg2, conBtns, "Size Error")
    End Select
    txtCode.SelStart = 0                        'highlight text in text box
    txtCode.SelLength = Len(txtCode.Text)
    txtCode.SetFocus                            'set focus
End Sub


Private Sub cmdExit_Click()
    Unload frmSweatshirts
End Sub

Private Sub Form_Load()
    frmSweatshirts.Top = (Screen.Height - frmSweatshirts.Height) / 2
    frmSweatshirts.Left = (Screen.Width - frmSweatshirts.Width) / 2
End Sub

Private Sub txtCode_Change()
    imgDesign.Picture = LoadPicture()
    lblSize.Caption = ""
End Sub

