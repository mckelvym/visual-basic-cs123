VERSION 5.00
Begin VB.Form frmFor 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "For Next Loop Examples"
   ClientHeight    =   4320
   ClientLeft      =   1110
   ClientTop       =   1485
   ClientWidth     =   7950
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4320
   ScaleWidth      =   7950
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
      Height          =   615
      Left            =   6360
      TabIndex        =   2
      Top             =   1800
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
      Height          =   615
      Left            =   6360
      TabIndex        =   0
      Top             =   360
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
      Height          =   615
      Left            =   6360
      TabIndex        =   1
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Image imgAirPlane 
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   360
      Picture         =   "For.frx":0000
      Stretch         =   -1  'True
      Top             =   3120
      Width           =   975
   End
End
Attribute VB_Name = "frmFor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExam1_Click()
    Dim intCount As Integer
    For intCount = 1 To 3 Step 1
        Print intCount
    Next intCount
End Sub

Private Sub cmdExam2_Click()
    Dim intCount As Integer
    For intCount = 0 To 6500 Step 50
        imgAirPlane.Left = intCount
    Next intCount
End Sub

Private Sub cmdExit_Click()
    End
End Sub


Private Sub Form_Load()
    frmFor.Top = (Screen.Height - frmFor.Height) / 2
    frmFor.Left = (Screen.Width - frmFor.Width) / 2
End Sub
