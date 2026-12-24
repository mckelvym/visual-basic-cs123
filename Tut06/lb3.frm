VERSION 5.00
Begin VB.Form frmTrans 
   Caption         =   "Rockets and Bicycles"
   ClientHeight    =   3915
   ClientLeft      =   1950
   ClientTop       =   1650
   ClientWidth     =   4260
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3915
   ScaleWidth      =   4260
   Begin VB.Image imgBike 
      Height          =   495
      Left            =   2880
      Picture         =   "lb3.frx":0000
      Stretch         =   -1  'True
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Image imgRocket 
      Height          =   495
      Left            =   1530
      Picture         =   "lb3.frx":0442
      Stretch         =   -1  'True
      Top             =   1530
      Width           =   1215
   End
   Begin VB.Label lblBike 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Bicycle"
      Height          =   495
      Left            =   2880
      TabIndex        =   1
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lblRocket 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Rocket"
      Height          =   495
      Left            =   1530
      TabIndex        =   0
      Top             =   930
      Width           =   1215
   End
End
Attribute VB_Name = "frmTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    frmTrans.Top = (Screen.Height - frmTrans.Height) / 2
    frmTrans.Left = (Screen.Width - frmTrans.Width) / 2
End Sub


