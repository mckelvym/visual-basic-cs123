VERSION 5.00
Begin VB.Form frmTotalDue 
   Caption         =   "Total Due Calculator"
   ClientHeight    =   2655
   ClientLeft      =   1140
   ClientTop       =   1515
   ClientWidth     =   4365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2655
   ScaleWidth      =   4365
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2235
      TabIndex        =   5
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton cmdCalc 
      Caption         =   "&Calculate"
      Height          =   495
      Left            =   915
      TabIndex        =   4
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox txtQuantity 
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
      Left            =   1200
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.OptionButton optRetail 
      Caption         =   "&Retail"
      Height          =   495
      Left            =   2760
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.OptionButton optWhole 
      Caption         =   "&Wholesale"
      Height          =   495
      Left            =   2760
      TabIndex        =   2
      Top             =   360
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.Label lblTotal 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Height          =   495
      Left            =   1200
      TabIndex        =   7
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Total due:"
      Height          =   195
      Left            =   360
      TabIndex        =   6
      Top             =   960
      Width           =   720
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Quantity:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   630
   End
End
Attribute VB_Name = "frmTotalDue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim curPrice As Currency

Private Sub cmdCalc_Click()
    Dim intQuantity As Integer
    intQuantity = Val(txtQuantity.Text)
    lblTotal.Caption = intQuantity * curPrice
    txtQuantity.SetFocus
    
End Sub


Private Sub cmdExit_Click()
    End
End Sub


Private Sub Form_Load()
    frmTotalDue.Top = (Screen.Height - frmTotalDue.Height) / 2
    frmTotalDue.Left = (Screen.Width - frmTotalDue.Width) / 2
End Sub

Private Sub optRetail_Click()
    curPrice = 15
    lblTotal.Caption = ""
End Sub

Private Sub optWhole_Click()
    curPrice = 10
    lblTotal.Caption = ""
End Sub

Private Sub txtQuantity_Change()
    lblTotal.Caption = ""
End Sub

Private Sub txtQuantity_GotFocus()
    txtQuantity.SelStart = 0
    txtQuantity.SelLength = Len(txtQuantity.Text)
End Sub
