VERSION 5.00
Begin VB.Form frmCtrAccum 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   Caption         =   "Do While and Do Until Examples"
   ClientHeight    =   3375
   ClientLeft      =   1200
   ClientTop       =   1605
   ClientWidth     =   4965
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3375
   ScaleWidth      =   4965
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   2040
      TabIndex        =   3
      Top             =   360
      Width           =   2535
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "E&xit"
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
         Left            =   360
         TabIndex        =   2
         Top             =   1800
         Width           =   1815
      End
      Begin VB.CommandButton cmdWhile 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Do &While "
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
         Left            =   360
         TabIndex        =   0
         Top             =   360
         Width           =   1815
      End
      Begin VB.CommandButton cmdUntil 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Do &Until "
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
         Left            =   360
         TabIndex        =   1
         Top             =   1080
         Width           =   1815
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Average sales:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   330
      TabIndex        =   5
      Top             =   1320
      Width           =   1365
   End
   Begin VB.Label lblAvg 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFF80&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   315
      TabIndex        =   4
      Top             =   1560
      Width           =   1455
   End
End
Attribute VB_Name = "frmCtrAccum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    End
End Sub

Private Sub cmdUntil_Click()
    Dim strSales As String
    Dim intNumSales As Integer  'counter
    Dim sngSumSales As Single   'accumulator
    Dim sngAvgSales As Single
    
    strSales = InputBox("Enter a sales amount. Click Cancel when finished.", "Input")
    Do
        intNumSales = intNumSales + 1               'update counter
        sngSumSales = sngSumSales + Val(strSales)   'update accumulator
        strSales = InputBox("Enter a sales amount. Click Cancel when finished.", "Input")
    Loop Until strSales = ""

    sngAvgSales = sngSumSales / intNumSales
    lblAvg.Caption = Format(sngAvgSales, "currency")
End Sub

Private Sub cmdWhile_Click()
    Dim strSales As String
    Dim intNumSales As Integer  'counter
    Dim sngSumSales As Single   'accumulator
    Dim sngAvgSales As Single
    
    strSales = InputBox("Enter a sales amount. Click Cancel when finished.", "Input")
    Do While strSales <> ""
        intNumSales = intNumSales + 1               'update counter
        sngSumSales = sngSumSales + Val(strSales)   'update accumulator
        strSales = InputBox("Enter a sales amount. Click Cancel when finished.", "Input")
    Loop

    sngAvgSales = sngSumSales / intNumSales
    lblAvg.Caption = Format(sngAvgSales, "currency")
End Sub

Private Sub Form_Load()
    frmCtrAccum.Top = (Screen.Height - frmCtrAccum.Height) / 2
    frmCtrAccum.Left = (Screen.Width - frmCtrAccum.Width) / 2
End Sub
