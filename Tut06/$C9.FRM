VERSION 5.00
Begin VB.Form frmBobCat 
   Caption         =   "BobCat Motors"
   ClientHeight    =   3630
   ClientLeft      =   1275
   ClientTop       =   1590
   ClientWidth     =   6690
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3630
   ScaleWidth      =   6690
   Begin VB.ListBox lstChoices 
      Height          =   1620
      Left            =   480
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   600
      Width           =   2775
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3240
      TabIndex        =   5
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   1920
      TabIndex        =   4
      Top             =   2640
      Width           =   1215
   End
   Begin VB.ListBox lstNames 
      Height          =   1620
      Left            =   3480
      Sorted          =   -1  'True
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   600
      Width           =   2655
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "&Names:"
      Height          =   195
      Left            =   3480
      TabIndex        =   2
      Top             =   360
      Width           =   540
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Listings:"
      Height          =   195
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   570
   End
End
Attribute VB_Name = "frmBobCat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmBobCat
End Sub


Private Sub cmdPrint_Click()
    PrintForm
End Sub


Private Sub Form_Load()
    frmBobCat.Top = (Screen.Height - frmBobCat.Height) / 2
    frmBobCat.Left = (Screen.Width - frmBobCat.Width) / 2
    lstChoices.AddItem "Full-time"
    lstChoices.AddItem "Part-time"
    lstChoices.AddItem "New Cars"
    lstChoices.AddItem "Used Cars"
    lstChoices.AddItem "Full-time/New Cars"
    lstChoices.AddItem "Full-time/Used Cars"
    lstChoices.AddItem "Part-time/New Cars"
    lstChoices.AddItem "Part-time/Used Cars"
    lstChoices.ListIndex = 0
End Sub

