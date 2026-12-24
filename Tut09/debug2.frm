VERSION 5.00
Begin VB.Form frmSalary 
   Caption         =   "Debugging Exercise 2"
   ClientHeight    =   2610
   ClientLeft      =   1155
   ClientTop       =   1545
   ClientWidth     =   5085
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   5085
   Begin VB.TextBox txtOldSalary 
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
      Left            =   1320
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   2760
      TabIndex        =   3
      Top             =   1080
      Width           =   1935
   End
   Begin VB.CommandButton cmdCalc 
      Caption         =   "&Calculate New Salary"
      Height          =   495
      Left            =   2760
      TabIndex        =   2
      Top             =   480
      Width           =   1935
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Raise rate:"
      Height          =   195
      Left            =   360
      TabIndex        =   4
      Top             =   1080
      Width           =   765
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "New salary:"
      Height          =   195
      Left            =   360
      TabIndex        =   6
      Top             =   1680
      Width           =   825
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "&Old salary:"
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   735
   End
   Begin VB.Label lblRate 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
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
      Height          =   495
      Left            =   1320
      TabIndex        =   5
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lblNewSalary 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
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
      Height          =   495
      Left            =   1320
      TabIndex        =   7
      Top             =   1680
      Width           =   1215
   End
End
Attribute VB_Name = "frmSalary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub cmdCalc_Click()
    Dim sngOld As Single, sngRate As Single, sngNew As Single
    sngOld = Val(txtOldSalary.Text)
    If sngOld >= 20000 Then
        sngRate = 0.06
    Else
        sngRate = 0.05
    End If
    sngNew = sngOld + sngOld * sngRate
    txtOldSalary.Text = Format(sngOld, "currency")
    lblRate.Caption = Format(sngRate, "percent")
    lblNewSalary.Caption = Format(sngNew, "currency")
End Sub


Private Sub cmdExit_Click()
    Unload frmSalary
End Sub

Private Sub Form_Load()
    frmSalary.Top = (Screen.Height - frmSalary.Height) / 2
    frmSalary.Left = (Screen.Width - frmSalary.Width) / 2
End Sub

Private Sub txtOldSalary_GotFocus()
    txtOldSalary.SelStart = 0
    txtOldSalary.SelLength = Len(txtOldSalary.Text)
End Sub


