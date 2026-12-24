VERSION 5.00
Begin VB.Form frmPrint 
   Caption         =   "Examples of the Print Method"
   ClientHeight    =   1860
   ClientLeft      =   1305
   ClientTop       =   1560
   ClientWidth     =   3840
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   1860
   ScaleWidth      =   3840
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   1320
      TabIndex        =   1
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   1320
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "frmPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdExit_Click()
    Unload frmPrint
End Sub

Private Sub cmdPrint_Click()

    'save current printer settings
    
    'change printer settings, then print
    
    Printer.Print Tab(5); "Willy Pinski"
    Printer.Print Tab(5); "Irene Jacobs"
    Printer.Print Tab(5); "Carol Istern"
    Printer.Print
    Printer.Print Tab(5); 123
    Printer.Print Tab(5); 171
    Printer.Print Tab(5); 900
    Printer.Print Tab(5); 325
    'send information to the printer
    
    'reset printer settings
    
End Sub

Private Sub Form_Load()
    frmPrint.Top = (Screen.Height - frmPrint.Height) / 2
    frmPrint.Left = (Screen.Width - frmPrint.Width) / 2
End Sub


