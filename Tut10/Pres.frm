VERSION 5.00
Begin VB.Form frmPres 
   Caption         =   "President Application"
   ClientHeight    =   2445
   ClientLeft      =   1605
   ClientTop       =   2070
   ClientWidth     =   5280
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2445
   ScaleWidth      =   5280
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   3360
      TabIndex        =   6
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton cmdNum 
      Caption         =   "&Display Number"
      Height          =   495
      Left            =   1920
      TabIndex        =   5
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton cmdName 
      Caption         =   "Display &Name"
      Height          =   495
      Left            =   480
      TabIndex        =   4
      Top             =   1560
      Width           =   1335
   End
   Begin VB.TextBox txtName 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      TabIndex        =   3
      Top             =   600
      Width           =   2775
   End
   Begin VB.TextBox txtNum 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   480
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Na&me:"
      Height          =   195
      Left            =   1920
      TabIndex        =   2
      Top             =   360
      Width           =   465
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Num&ber:"
      Height          =   195
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   600
   End
End
Attribute VB_Name = "frmPres"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdExit_Click()
    Unload frmPres
End Sub


Private Sub cmdName_Click()
    Const conBtns = vbOKOnly + vbInformation _
            + vbDefaultButton1 + vbApplicationModal
    Const conMsg1 = "The name of president "
    Const conMsg2 = " is not available."
    Dim intNum As Integer                   'president number
    Dim intAns As Integer
    intNum = Val(txtNum.Text)
    If intNum >= 1 And intNum <= 10 Then    'subscript is in range
        txtName.Text = strPresArray(intNum)
    Else                                    'subscript is not in range
        txtName.Text = ""
        intAns = MsgBox(conMsg1 & intNum & conMsg2, conBtns, "Presidents")
    End If
    txtNum.SetFocus
End Sub

Private Sub cmdNum_Click()
    Const conBtns = vbOKOnly + vbInformation _
                + vbDefaultButton1 + vbApplicationModal
    Const conMsg = "This president's number is not available."
    Dim intSub As Integer, intAns As Integer, strFound As String
        
    'initialize intSub and strFound variables
    intSub = 1
    strFound = "N"
    'search array for president's name
    Do While intSub < 11 And strFound = "N"
        If UCase(strPresArray(intSub)) = UCase(Trim(txtName.Text)) Then
            txtNum.Text = intSub    'name is found in the array
            strFound = "Y"
        Else
            intSub = intSub + 1     'continue search
        End If
    Loop
    
    'determine if a match was found
    If strFound = "N" Then        'no matching name was found in the array
        txtNum.Text = ""
        intAns = MsgBox(conMsg, conBtns, "Presidents")
    End If
    txtName.SetFocus
End Sub

Private Sub Form_Load()
    frmPres.Left = (Screen.Width - frmPres.Width) / 2
    frmPres.Top = (Screen.Height - frmPres.Height) / 2
    strPresArray(1) = "George Washington"
    strPresArray(2) = "John Adams"
    strPresArray(3) = "Thomas Jefferson"
    strPresArray(4) = "James Madison"
    strPresArray(5) = "James Monroe"
    strPresArray(6) = "John Quincy Adams"
    strPresArray(7) = "Andrew Jackson"
    strPresArray(8) = "Martin Van Buren"
    strPresArray(9) = "William Henry Harrison"
    strPresArray(10) = "John Tyler"
End Sub
Private Sub txtName_GotFocus()
    txtName.SelStart = 0
    txtName.SelLength = Len(txtName.Text)
End Sub


Private Sub txtNum_GotFocus()
    txtNum.SelStart = 0
    txtNum.SelLength = Len(txtNum.Text)
End Sub

