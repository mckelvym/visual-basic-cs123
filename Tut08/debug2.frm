VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmItem 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Item Information"
   ClientHeight    =   2400
   ClientLeft      =   1620
   ClientTop       =   2745
   ClientWidth     =   4890
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2400
   ScaleWidth      =   4890
   Begin VB.CommandButton cmdDisplay 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "&Display  Record"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2760
      TabIndex        =   7
      Top             =   960
      Width           =   1695
   End
   Begin MSComDlg.CommonDialog dlgItem 
      Left            =   3960
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtNum 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtPrice 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   5
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdEnter 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "&Enter Record"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2760
      TabIndex        =   6
      Top             =   360
      Width           =   1695
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1200
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Number:"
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
      Height          =   240
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   765
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Price:"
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
      Height          =   240
      Left            =   360
      TabIndex        =   4
      Top             =   1560
      Width           =   510
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "&Item:"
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
      Height          =   240
      Left            =   360
      TabIndex        =   2
      Top             =   960
      Width           =   420
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileNew 
         Caption         =   "&New..."
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuFileOpen 
         Caption         =   "&Open..."
         Shortcut        =   ^O
      End
      Begin VB.Menu Hyphen1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdDisplay_Click()
    Dim intNumRec As Integer, udtItemRec As ItemStruc
    intNumRec = Val(txtNum.Text)
    If intNumRec > 0 And intNumRec < 11 Then
        Get #1, intNumRec, udtItemRec
    End If
    txtItem.Text = udtItemRec.strName
    txtPrice.Text = udtItemRec.sngPrice
    txtNum.SetFocus
End Sub

Private Sub cmdEnter_Click()
    Dim intNumRec As Integer, udtItemRec As ItemStruc
    intNumRec = Val(txtNum.Text)
    udtItemRec.strName = txtItem.Text
    udtItemRec.sngPrice = Val(txtPrice.Text)
    If intNumRec > 0 And intNumRec < 11 Then
        Put #1, intNumRec, udtItemRec
    End If
    txtNum.SetFocus
End Sub


Private Sub Form_Load()
    frmItem.Left = (Screen.Width - frmItem.Width) / 2
    frmItem.Top = (Screen.Height - frmItem.Height) / 2
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Close #1
End Sub


Private Sub mnuFileExit_Click()
    Unload frmItem
End Sub

Private Sub mnuFileNew_Click()
    On Error GoTo NewErrHandler
    dlgItem.CancelError = True
    dlgItem.Flags = cdlOFNOverwritePrompt
    dlgItem.Filter = "Data (*.dat) | *.dat"
    dlgItem.ShowSave
    Call Initialize(dlgItem.FileName)
    cmdEnter.Enabled = True
    cmdDisplay.Enabled = True
    Exit Sub
    
NewErrHandler:
End Sub

Private Sub mnuFileOpen_Click()
    Dim intRecNum As Integer, udtItemRec As ItemStruc
    On Error GoTo OpenErrHandler
    dlgItem.CancelError = True
    dlgItem.Flags = cdlOFNFileMustExist
    dlgItem.Filter = "Data (*.dat) | *.dat"
    dlgItem.FileName = ""
    dlgItem.ShowOpen
    Close #1
    Open dlgItem.FileName For Random As #1 Len = Len(udtItemRec)
    frmItem.Caption = dlgItem.FileName & " - Item Information"
    cmdEnter.Enabled = True
    cmdDisplay.Enabled = True
    Exit Sub
    
OpenErrHandler:
End Sub

Private Sub txtItem_GotFocus()
    txtItem.SelStart = 0
    txtItem.SelLength = Len(txtItem.Text)
End Sub

Private Sub txtNum_Change()
    txtItem.Text = ""
    txtPrice.Text = ""
End Sub

Private Sub txtNum_GotFocus()
    txtNum.SelStart = 0
    txtNum.SelLength = Len(txtNum.Text)
End Sub


Private Sub txtPrice_GotFocus()
    txtPrice.SelStart = 0
    txtPrice.SelLength = Len(txtPrice.Text)
End Sub

Private Sub Initialize(strFileName As String)
    Dim intRecNum As Integer, udtItemRec As ItemStruc
    On Error GoTo InitErrHandler
    udtItemRec.strName = Space(20)          'initialize field variables
    udtItemRec.sngPrice = 0
    Close #1
    Open strFileName For Random As #1 Len = Len(udtItemRec)
    For intRecNum = 0 To 9
        Put #1, intRecNum, udtItemRec       'initialize each record
    Next intRecNum
    frmItem.Caption = strFileName & " - Item Information"
    Exit Sub
    
InitErrHandler:
End Sub
