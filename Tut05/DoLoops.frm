VERSION 5.00
Begin VB.Form frmDo 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Do While and Do Until Examples"
   ClientHeight    =   2820
   ClientLeft      =   1125
   ClientTop       =   1515
   ClientWidth     =   4275
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2820
   ScaleWidth      =   4275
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
      Left            =   2640
      TabIndex        =   2
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton cmdWhile 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Do &While"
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
      Left            =   2640
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton cmdUntil 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Do &Until"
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
      Left            =   2640
      TabIndex        =   1
      Top             =   1080
      Width           =   1215
   End
End
Attribute VB_Name = "frmDo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdWhile_Click()
    Dim intCount As Integer
    intCount = 1
    Do While intCount <= 3
        Print intCount
        intCount = intCount + 1
    Loop
End Sub

Private Sub cmdUntil_Click()
    Dim intCount As Integer
    intCount = 1
    Do
        Print intCount
        intCount = intCount + 1
    Loop Until intCount > 3
End Sub

Private Sub cmdExit_Click()
    End
End Sub

Private Sub Form_Load()
    frmDo.Top = (Screen.Height - frmDo.Height) / 2
    frmDo.Left = (Screen.Width - frmDo.Width) / 2
End Sub

