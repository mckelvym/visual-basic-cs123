VERSION 5.00
Begin VB.Form frmRocket 
   Caption         =   "Rocket Race"
   ClientHeight    =   4140
   ClientLeft      =   1140
   ClientTop       =   1515
   ClientWidth     =   6690
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4140
   ScaleWidth      =   6690
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   3000
      TabIndex        =   0
      Top             =   5040
      Width           =   3735
      Begin VB.CommandButton cmdExit 
         Caption         =   "E&xit"
         Height          =   495
         Left            =   1920
         TabIndex        =   2
         Top             =   480
         Width           =   1215
      End
      Begin VB.CommandButton cmdStart 
         Caption         =   "&Start Race"
         Height          =   495
         Left            =   600
         TabIndex        =   1
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.Image imgRocket2 
      Height          =   720
      Left            =   4920
      Picture         =   "Rocket.frx":0000
      Stretch         =   -1  'True
      Top             =   4200
      Width           =   615
   End
   Begin VB.Image imgRocket1 
      Height          =   720
      Left            =   4080
      Picture         =   "Rocket.frx":0442
      Stretch         =   -1  'True
      Top             =   4200
      Width           =   615
   End
End
Attribute VB_Name = "frmRocket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    End
End Sub

Private Sub cmdStart_Click()
    Dim intRnd1 As Integer, intRnd2 As Integer
    Randomize
    Do While imgRocket1.Top > 0 And imgRocket2.Top > 0    'do the loop while neither
        intRnd1 = Int((50 - 10 + 1) * Rnd + 10)           'rocket ship is at the top
        intRnd2 = Int((50 - 10 + 1) * Rnd + 10)
        imgRocket1.Top = imgRocket1.Top - intRnd1         'subtract random number
        imgRocket2.Top = imgRocket2.Top - intRnd2         'from the Top property
    Loop
    If imgRocket1.Top <= 0 And imgRocket2.Top <= 0 Then   'both rockets are at top
        MsgBox "It's a tie!!"
    Else
        If imgRocket1.Top <= 0 Then                       'first rocket is at top
            MsgBox "Rocket 1 wins!!"
        Else
            MsgBox "Rocket 2 wins!!"                      'second rocket is at top
        End If
    End If
    imgRocket1.Top = 4200                                 'reset the rockets for the
    imgRocket2.Top = 4200                                 'next race
End Sub

Private Sub Form_Load()

End Sub


