VERSION 5.00
Begin VB.Form frmTTT 
   Caption         =   "Tic-Tac-Toe"
   ClientHeight    =   3525
   ClientLeft      =   1305
   ClientTop       =   1575
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3525
   ScaleWidth      =   5685
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   4080
      TabIndex        =   37
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "&Clear"
      Height          =   495
      Left            =   4080
      TabIndex        =   36
      Top             =   360
      Width           =   1215
   End
   Begin VB.Frame Frame9 
      Height          =   975
      Left            =   2760
      TabIndex        =   32
      Top             =   2160
      Width           =   1095
      Begin VB.OptionButton Option17 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option18 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label9 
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
         Height          =   375
         Left            =   240
         TabIndex        =   35
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame8 
      Height          =   975
      Left            =   1560
      TabIndex        =   28
      Top             =   2160
      Width           =   1095
      Begin VB.OptionButton Option15 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option16 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label8 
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
         Height          =   375
         Left            =   240
         TabIndex        =   31
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame7 
      Height          =   975
      Left            =   360
      TabIndex        =   24
      Top             =   2160
      Width           =   1095
      Begin VB.OptionButton Option13 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option14 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label7 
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
         Height          =   375
         Left            =   240
         TabIndex        =   27
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame6 
      Height          =   975
      Left            =   2760
      TabIndex        =   20
      Top             =   1200
      Width           =   1095
      Begin VB.OptionButton Option11 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option12 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label6 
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
         Height          =   375
         Left            =   240
         TabIndex        =   23
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame5 
      Height          =   975
      Left            =   1560
      TabIndex        =   16
      Top             =   1200
      Width           =   1095
      Begin VB.OptionButton Option9 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option10 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label5 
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
         Height          =   375
         Left            =   240
         TabIndex        =   19
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame4 
      Height          =   975
      Left            =   360
      TabIndex        =   12
      Top             =   1200
      Width           =   1095
      Begin VB.OptionButton Option7 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option8 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label4 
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
         Height          =   375
         Left            =   240
         TabIndex        =   15
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame3 
      Height          =   975
      Left            =   2760
      TabIndex        =   8
      Top             =   240
      Width           =   1095
      Begin VB.OptionButton Option5 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option6 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label3 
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
         Height          =   375
         Left            =   240
         TabIndex        =   11
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   1560
      TabIndex        =   4
      Top             =   240
      Width           =   1095
      Begin VB.OptionButton Option3 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option4 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label2 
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
         Height          =   375
         Left            =   240
         TabIndex        =   7
         Top             =   480
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   1095
      Begin VB.OptionButton Option2 
         Caption         =   "O"
         Height          =   255
         Left            =   600
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.OptionButton Option1 
         Caption         =   "X"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label1 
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
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Top             =   480
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmTTT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdExit_Click()
    Unload frmTTT
End Sub

Private Sub Form_Load()
    frmTTT.Top = (Screen.Height - frmTTT.Height) / 2
    frmTTT.Left = (Screen.Width - frmTTT.Width) / 2
End Sub


