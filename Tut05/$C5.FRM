VERSION 5.00
Begin VB.Form frmTextAlign 
   Caption         =   "Text Box Alignment"
   ClientHeight    =   2085
   ClientLeft      =   1290
   ClientTop       =   1680
   ClientWidth     =   3570
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2085
   ScaleWidth      =   3570
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   1920
      TabIndex        =   7
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdCalc 
      Caption         =   "&Calculate"
      Height          =   495
      Left            =   1920
      TabIndex        =   6
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtSecond 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   3
      Top             =   840
      Width           =   615
   End
   Begin VB.TextBox txtFirst 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   1
      Top             =   360
      Width           =   615
   End
   Begin VB.Label lblTotal 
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
      Height          =   375
      Left            =   1080
      TabIndex        =   5
      Top             =   1320
      Width           =   615
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
      Height          =   195
      Left            =   360
      TabIndex        =   4
      Top             =   1320
      Width           =   405
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Second:"
      Height          =   195
      Left            =   360
      TabIndex        =   2
      Top             =   840
      Width           =   600
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&First:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   330
   End
End
Attribute VB_Name = "frmTextAlign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCalc_Click()
    Dim sngFirst As Single, sngSecond As Single
    Dim sngTotal As Single
    sngFirst = Val(txtFirst.Text)
    sngSecond = Val(txtSecond.Text)
    sngTotal = sngFirst + sngSecond
    lblTotal.Caption = sngTotal
End Sub


Private Sub cmdExit_Click()
    Unload frmTextAlign
End Sub

Private Sub Form_Load()
    frmTextAlign.Top = (Screen.Height - frmTextAlign.Height) / 2
    frmTextAlign.Left = (Screen.Width - frmTextAlign.Width) / 2
End Sub


