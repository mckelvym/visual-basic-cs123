VERSION 5.00
Begin VB.Form frmCopyright 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   0  'None
   Caption         =   "Interlocking Software Company"
   ClientHeight    =   5175
   ClientLeft      =   1215
   ClientTop       =   1485
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   ScaleHeight     =   5175
   ScaleWidth      =   6855
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Click our logo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6615
      Begin VB.CommandButton cmdExit 
         Caption         =   "Exit"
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
         Left            =   5040
         TabIndex        =   1
         Top             =   240
         Width           =   1215
      End
      Begin VB.Image imgLogo 
         Height          =   3570
         Left            =   120
         Picture         =   "Lc6.frx":0000
         Stretch         =   -1  'True
         Top             =   360
         Width           =   3675
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         Caption         =   "Copyright Year 2000"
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
         Left            =   4080
         TabIndex        =   3
         Top             =   1440
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblAuthor 
         AutoSize        =   -1  'True
         Caption         =   "Written By Diane Zak"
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
         Left            =   4080
         TabIndex        =   2
         Top             =   960
         Visible         =   0   'False
         Width           =   2250
      End
   End
End
Attribute VB_Name = "frmCopyright"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdExit_Click()
    End
    
End Sub

Private Sub imgLogo_Click()
    lblAuthor.Visible = True
    lblYear.Visible = True
    
End Sub


