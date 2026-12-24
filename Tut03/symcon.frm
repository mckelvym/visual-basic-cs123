VERSION 5.00
Begin VB.Form frmArea 
   Caption         =   "Symbolic Constant Example"
   ClientHeight    =   1650
   ClientLeft      =   1140
   ClientTop       =   2100
   ClientWidth     =   6105
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1650
   ScaleWidth      =   6105
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   4080
      TabIndex        =   5
      Top             =   840
      Width           =   1695
   End
   Begin VB.CommandButton cmdCalc 
      Caption         =   "&Calculate the Area"
      Height          =   495
      Left            =   4080
      TabIndex        =   2
      Top             =   240
      Width           =   1695
   End
   Begin VB.TextBox txtRadius 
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
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label lblArea 
      Height          =   495
      Left            =   2160
      TabIndex        =   4
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Area of a circle:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   3
      Top             =   840
      Width           =   1380
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Enter the &radius:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1425
   End
End
Attribute VB_Name = "frmArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCalc_Click()
    'declare constant and variables
    
    Dim sngRadius As Single, sngArea As Single
    'assign value to radius variable
    sngRadius = Val(txtRadius.Text)
    'calculate the area
    
    'display area in label control
    lblArea.Caption = Format(sngArea, "standard")
    
End Sub

Private Sub cmdExit_Click()
    End
    
End Sub

Private Sub Form_Load()
    frmArea.Top = (Screen.Height - frmArea.Height) / 2
    frmArea.Left = (Screen.Width - frmArea.Width) / 2
    
End Sub


