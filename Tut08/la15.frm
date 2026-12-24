VERSION 5.00
Begin VB.Form frmCd 
   Caption         =   "CD Collection"
   ClientHeight    =   3030
   ClientLeft      =   1140
   ClientTop       =   1515
   ClientWidth     =   4530
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3030
   ScaleWidth      =   4530
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2880
      TabIndex        =   9
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton cmdInit 
      Caption         =   "&Initialize"
      Height          =   495
      Left            =   2880
      TabIndex        =   8
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdDisplay 
      Caption         =   "&Display CD"
      Height          =   495
      Left            =   2880
      TabIndex        =   7
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdEnter 
      Caption         =   "&Enter CD"
      Default         =   -1  'True
      Height          =   495
      Left            =   2880
      TabIndex        =   6
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtArtist 
      Height          =   495
      Left            =   1200
      TabIndex        =   5
      Top             =   1560
      Width           =   1455
   End
   Begin VB.TextBox txtName 
      Height          =   495
      Left            =   1200
      TabIndex        =   3
      Top             =   960
      Width           =   1455
   End
   Begin VB.TextBox txtNumber 
      Height          =   495
      Left            =   1200
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label4 
      Caption         =   "&Artist"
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
      Left            =   360
      TabIndex        =   4
      Top             =   1560
      Width           =   435
   End
   Begin VB.Label Label3 
      Caption         =   "&Name"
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
      Left            =   360
      TabIndex        =   2
      Top             =   960
      Width           =   555
   End
   Begin VB.Label Label2 
      Caption         =   "Num&ber:"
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
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   765
   End
End
Attribute VB_Name = "frmCd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    frmCd.Top = (Screen.Height - frmCd.Height) / 2
    frmCd.Left = (Screen.Width - frmCd.Width) / 2
End Sub


Private Sub txtArtist_GotFocus()
    txtArtist.SelStart = 0
    txtArtist.SelLength = Len(txtArtist.Text)
End Sub


Private Sub txtName_GotFocus()
    txtName.SelStart = 0
    txtName.SelLength = Len(txtName.Text)
End Sub


Private Sub txtNumber_GotFocus()
    txtNumber.SelStart = 0
    txtNumber.SelLength = Len(txtNumber.Text)
End Sub


