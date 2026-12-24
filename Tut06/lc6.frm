VERSION 5.00
Begin VB.Form frmComputer 
   Caption         =   "Computer Warehouse"
   ClientHeight    =   1950
   ClientLeft      =   1140
   ClientTop       =   1545
   ClientWidth     =   2190
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   1950
   ScaleWidth      =   2190
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox lstItem 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   360
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "&Item:"
      Height          =   195
      Left            =   375
      TabIndex        =   0
      Top             =   360
      Width           =   1065
   End
End
Attribute VB_Name = "frmComputer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    frmComputer.Top = (Screen.Height - frmComputer.Height) / 2
    frmComputer.Left = (Screen.Width - frmComputer.Width) / 2
    lstItem.AddItem "ABC11"
    lstItem.AddItem "CVA33"
    lstItem.AddItem "BDX22"
    lstItem.ListIndex = 0
End Sub


