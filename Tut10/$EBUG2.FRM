VERSION 5.00
Begin VB.Form frmDebug2 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Debugging Example 2"
   ClientHeight    =   1875
   ClientLeft      =   1425
   ClientTop       =   1665
   ClientWidth     =   4815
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
   ScaleHeight     =   1875
   ScaleWidth      =   4815
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2640
      TabIndex        =   1
      Top             =   840
      Width           =   1815
   End
   Begin VB.CommandButton cmdTotal 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "&Display Total"
      Height          =   495
      Left            =   2640
      TabIndex        =   0
      Top             =   240
      Width           =   1815
   End
End
Attribute VB_Name = "frmDebug2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmDebug2
End Sub

Private Sub cmdTotal_Click()
    Dim intX As Integer, intTotal As Integer
    For intX = 1 To 4 Step 1
        intTotal = intTotal + intX ^ 2
    Next intX
    Cls     'clears text printed by the Print form method
    Print "The total is: "; intTotal
End Sub

Private Sub Form_Load()
    frmDebug2.Top = (Screen.Height - frmDebug2.Height) / 2
    frmDebug2.Left = (Screen.Width - frmDebug2.Width) / 2
End Sub
