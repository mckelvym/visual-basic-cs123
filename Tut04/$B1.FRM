VERSION 5.00
Begin VB.Form frmStates 
   Caption         =   "States and Capitals"
   ClientHeight    =   4260
   ClientLeft      =   1215
   ClientTop       =   1545
   ClientWidth     =   6315
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4260
   ScaleWidth      =   6315
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   495
      Left            =   4680
      TabIndex        =   12
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   495
      Left            =   4680
      TabIndex        =   11
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton cmdCheck 
      Caption         =   "Chec&k Answer"
      Height          =   495
      Left            =   4680
      TabIndex        =   10
      Top             =   480
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Capital"
      Height          =   3495
      Left            =   2400
      TabIndex        =   14
      Top             =   360
      Width           =   1815
      Begin VB.OptionButton optDen 
         Caption         =   "&Denver"
         Height          =   495
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optMad 
         Caption         =   "&Madison"
         Height          =   495
         Left            =   240
         TabIndex        =   6
         Top             =   840
         Width           =   1215
      End
      Begin VB.OptionButton optSac 
         Caption         =   "&Sacramento"
         Height          =   495
         Left            =   240
         TabIndex        =   7
         Top             =   1440
         Width           =   1215
      End
      Begin VB.OptionButton optSal 
         Caption         =   "S&alem"
         Height          =   495
         Left            =   240
         TabIndex        =   8
         Top             =   2040
         Width           =   1215
      End
      Begin VB.OptionButton optSpr 
         Caption         =   "Sp&ringfield"
         Height          =   495
         Left            =   240
         TabIndex        =   9
         Top             =   2760
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "State"
      Height          =   3495
      Left            =   360
      TabIndex        =   13
      Top             =   360
      Width           =   1815
      Begin VB.OptionButton optWis 
         Caption         =   "&Wisconsin"
         Height          =   495
         Left            =   240
         TabIndex        =   4
         Top             =   2760
         Width           =   1215
      End
      Begin VB.OptionButton optOre 
         Caption         =   "&Oregon"
         Height          =   495
         Left            =   240
         TabIndex        =   3
         Top             =   2040
         Width           =   1215
      End
      Begin VB.OptionButton optIll 
         Caption         =   "&Illinois"
         Height          =   495
         Left            =   240
         TabIndex        =   2
         Top             =   1440
         Width           =   1215
      End
      Begin VB.OptionButton optCol 
         Caption         =   "Co&lorado"
         Height          =   495
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   1215
      End
      Begin VB.OptionButton optCal 
         Caption         =   "&California"
         Height          =   495
         Left            =   240
         TabIndex        =   0
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Label lblMsg 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   4680
      TabIndex        =   15
      Top             =   3240
      Width           =   1215
   End
End
Attribute VB_Name = "frmStates"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
