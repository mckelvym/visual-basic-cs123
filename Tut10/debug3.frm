VERSION 5.00
Begin VB.Form frmDebug3 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Debugging Example 3"
   ClientHeight    =   3270
   ClientLeft      =   1350
   ClientTop       =   1620
   ClientWidth     =   5070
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
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3270
   ScaleWidth      =   5070
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2640
      TabIndex        =   1
      Top             =   2400
      Width           =   2055
   End
   Begin VB.CommandButton cmdCalc 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "&Calculate Average"
      Height          =   495
      Left            =   480
      TabIndex        =   0
      Top             =   2400
      Width           =   2055
   End
End
Attribute VB_Name = "frmDebug3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCalc_Click()
    Dim intX As Integer, intNumber As Integer
    Dim intTotNum As Integer, sngAverage As Single
    Cls     'clears text printed by the Print method
    For intX = 1 To 2 Step 1
        intNumber = Val(InputBox("Enter a number", "Number Entry"))
        Print intNumber
        intTotNum = intNumber + intNumber
    Next intX

    sngAverage = intTotNum / (intX - 1)
    Print "The average number is: "; sngAverage
End Sub

Private Sub cmdExit_Click()
    Unload frmDebug3
End Sub

Private Sub Form_Load()
    frmDebug3.Left = (Screen.Width - frmDebug3.Width) / 2
    frmDebug3.Top = (Screen.Height - frmDebug3.Height) / 2
End Sub
