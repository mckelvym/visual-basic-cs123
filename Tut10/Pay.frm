VERSION 5.00
Begin VB.Form frmColfax 
   Caption         =   "Colfax Industries"
   ClientHeight    =   4245
   ClientLeft      =   1245
   ClientTop       =   1830
   ClientWidth     =   7935
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4245
   ScaleWidth      =   7935
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFilePrint 
         Caption         =   "&Print"
      End
      Begin VB.Menu Hyphen 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmColfax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Load()
    frmColfax.Top = (Screen.Height - frmColfax.Height) / 2
    frmColfax.Left = (Screen.Width - frmColfax.Width) / 2

End Sub
Private Sub mnuFileExit_Click()
    Unload frmColfax
End Sub
Private Sub mnuFilePrint_Click()
    PrintForm
End Sub

