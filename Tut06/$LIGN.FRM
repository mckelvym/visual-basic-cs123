VERSION 5.00
Begin VB.Form frmAlign 
   Caption         =   "Examples of RSet Statement"
   ClientHeight    =   2475
   ClientLeft      =   1215
   ClientTop       =   1755
   ClientWidth     =   3630
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2475
   ScaleWidth      =   3630
   Begin VB.CommandButton cmdWith 
      Caption         =   "Print with &RSet"
      Height          =   495
      Left            =   960
      TabIndex        =   1
      Top             =   960
      Width           =   1695
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   960
      TabIndex        =   2
      Top             =   1560
      Width           =   1695
   End
   Begin VB.CommandButton cmdWithout 
      Caption         =   "&Print without RSet"
      Height          =   495
      Left            =   960
      TabIndex        =   0
      Top             =   360
      Width           =   1695
   End
End
Attribute VB_Name = "frmAlign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdExit_Click()
    Unload frmAlign
End Sub

Private Sub cmdWithout_Click()
    Dim strFont As String, sngSize As Single
    'save current printer settings
    strFont = Printer.Font
    sngSize = Printer.FontSize
    'change printer settings, then print
    Printer.Font = "courier new"
    Printer.FontSize = 10
    Printer.Print Tab(5); "Amount"
    Printer.Print Tab(5); Format(12.5, "fixed")
    Printer.Print Tab(5); Format(1.35, "fixed")
    Printer.Print Tab(5); Format(106, "fixed")
    'send information to the printer
    Printer.EndDoc
    'reset printer settings
    Printer.Font = strFont
    Printer.FontSize = sngSize
End Sub

Private Sub cmdWith_Click()
    Dim strFont As String, sngSize As Single
    'declare a fixed-length String variable
    
    'save current printer settings
    strFont = Printer.Font
    sngSize = Printer.FontSize
    'change printer settings
    Printer.Font = "courier new"
    Printer.FontSize = 10
    'use RSet statement and Format function to align, then print
    
    'send information to the printer
    Printer.EndDoc
    'reset printer settings
    Printer.Font = strFont
    Printer.FontSize = sngSize
End Sub


Private Sub Form_Load()
    frmAlign.Top = (Screen.Height - frmAlign.Height) / 2
    frmAlign.Left = (Screen.Width - frmAlign.Width) / 2
End Sub


