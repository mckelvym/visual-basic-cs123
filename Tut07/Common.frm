VERSION 5.00
Begin VB.Form frmCommon 
   Caption         =   "Common Dialog Control Examples"
   ClientHeight    =   4230
   ClientLeft      =   1605
   ClientTop       =   1650
   ClientWidth     =   5205
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4230
   ScaleWidth      =   5205
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3360
      TabIndex        =   5
      Top             =   3360
      Width           =   1335
   End
   Begin VB.TextBox txtEdit 
      ForeColor       =   &H00000000&
      Height          =   1095
      Left            =   480
      TabIndex        =   6
      Text            =   "Text"
      Top             =   2160
      Width           =   2415
   End
   Begin VB.CommandButton cmdColor 
      Caption         =   "&Color Dialog"
      Height          =   495
      Left            =   3360
      TabIndex        =   4
      Top             =   2760
      Width           =   1335
   End
   Begin VB.CommandButton cmdFont 
      Caption         =   "&Font Dialog"
      Height          =   495
      Left            =   3360
      TabIndex        =   3
      Top             =   2160
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrinter 
      Caption         =   "&Print Dialog"
      Height          =   495
      Left            =   3360
      TabIndex        =   2
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save &As Dialog"
      Height          =   495
      Left            =   3360
      TabIndex        =   1
      Top             =   960
      Width           =   1335
   End
   Begin VB.CommandButton cmdOpen 
      Caption         =   "&Open Dialog"
      Height          =   495
      Left            =   3360
      TabIndex        =   0
      Top             =   360
      Width           =   1335
   End
End
Attribute VB_Name = "frmCommon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload frmCommon
End Sub


Private Sub cmdFont_Click()
    
    dlgCommon.FontName = txtEdit.FontName
    dlgCommon.FontBold = txtEdit.FontBold
    dlgCommon.FontItalic = txtEdit.FontItalic
    dlgCommon.FontSize = txtEdit.FontSize
    
    txtEdit.FontName = dlgCommon.FontName
    txtEdit.FontBold = dlgCommon.FontBold
    txtEdit.FontItalic = dlgCommon.FontItalic
    txtEdit.FontSize = dlgCommon.FontSize
    
End Sub

Private Sub Form_Load()
    frmCommon.Top = (Screen.Height - frmCommon.Height) / 2
    frmCommon.Left = (Screen.Width - frmCommon.Width) / 2
End Sub

Private Sub txtEdit_GotFocus()
    txtEdit.SelStart = 0
    txtEdit.SelLength = Len(txtEdit.Text)
End Sub

