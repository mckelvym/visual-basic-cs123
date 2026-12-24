VERSION 5.00
Begin VB.Form frmDisplay 
   Caption         =   "Val and Data Type Conversion Functions"
   ClientHeight    =   4350
   ClientLeft      =   1695
   ClientTop       =   1515
   ClientWidth     =   5295
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4350
   ScaleWidth      =   5295
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3720
      TabIndex        =   1
      Top             =   1560
      Width           =   1215
   End
   Begin VB.PictureBox picOriginal 
      Height          =   2895
      Left            =   360
      ScaleHeight     =   2835
      ScaleWidth      =   915
      TabIndex        =   6
      Top             =   1080
      Width           =   975
   End
   Begin VB.PictureBox picConversion 
      Height          =   2895
      Left            =   2520
      ScaleHeight     =   2835
      ScaleWidth      =   915
      TabIndex        =   5
      Top             =   1080
      Width           =   975
   End
   Begin VB.PictureBox picVal 
      Height          =   2895
      Left            =   1440
      ScaleHeight     =   2835
      ScaleWidth      =   915
      TabIndex        =   2
      Top             =   1080
      Width           =   975
   End
   Begin VB.CommandButton cmdDisplay 
      Caption         =   "&Display"
      Default         =   -1  'True
      Height          =   495
      Left            =   3720
      TabIndex        =   0
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Original entry"
      Height          =   195
      Left            =   360
      TabIndex        =   7
      Top             =   720
      Width           =   915
   End
   Begin VB.Label Label2 
      Caption         =   "Data type conversion functions"
      Height          =   555
      Left            =   2520
      TabIndex        =   4
      Top             =   360
      Width           =   1050
   End
   Begin VB.Label Label1 
      Caption         =   "Val function"
      Height          =   195
      Left            =   1440
      TabIndex        =   3
      Top             =   720
      Width           =   840
   End
End
Attribute VB_Name = "frmDisplay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdDisplay_Click()
    picOriginal.Cls
    picVal.Cls
    picConversion.Cls
    picOriginal.Print "1,230"
    picVal.Print Val("1,230")
    picConversion.Print CSng("1,230")
    picOriginal.Print "3/20/99"
    picVal.Print Val("3/20/99")
    picConversion.Print CDate("3/20/99")
    picOriginal.Print "555-5555"
    picVal.Print Val("555-5555")
    picConversion.Print CStr("555-5555")
    picOriginal.Print "$2.45"
    picVal.Print Val("$2.45")
    picConversion.Print CCur("$2.45")
End Sub

Private Sub cmdExit_Click()
    End
End Sub


Private Sub Form_Load()
    frmDisplay.Top = (Screen.Height - frmDisplay.Height) / 2
    frmDisplay.Left = (Screen.Width - frmDisplay.Width) / 2
    
End Sub


