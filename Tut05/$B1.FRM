VERSION 5.00
Begin VB.Form frmImages 
   Caption         =   "Control Array Example"
   ClientHeight    =   3690
   ClientLeft      =   1170
   ClientTop       =   1545
   ClientWidth     =   6180
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   3690
   ScaleWidth      =   6180
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      Height          =   615
      Left            =   4920
      TabIndex        =   0
      Top             =   1920
      Width           =   855
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   615
      Left            =   4920
      TabIndex        =   1
      Top             =   2640
      Width           =   855
   End
   Begin VB.OptionButton Option5 
      Caption         =   "Su&n"
      Height          =   495
      Left            =   360
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.OptionButton Option4 
      Caption         =   "&Snow"
      Height          =   495
      Left            =   360
      TabIndex        =   5
      Top             =   2160
      Width           =   1215
   End
   Begin VB.OptionButton Option3 
      Caption         =   "&Rain"
      Height          =   495
      Left            =   360
      TabIndex        =   4
      Top             =   1560
      Width           =   1215
   End
   Begin VB.OptionButton Option2 
      Caption         =   "&Lightening"
      Height          =   495
      Left            =   360
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      Caption         =   "&Cloud"
      Height          =   495
      Left            =   360
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.Image Image5 
      Height          =   480
      Left            =   4080
      Picture         =   "lb1.frx":0000
      Top             =   2760
      Width           =   480
   End
   Begin VB.Image Image4 
      Height          =   480
      Left            =   4080
      Picture         =   "lb1.frx":0442
      Top             =   2160
      Width           =   480
   End
   Begin VB.Image Image3 
      Height          =   480
      Left            =   4080
      Picture         =   "lb1.frx":0884
      Top             =   1560
      Width           =   480
   End
   Begin VB.Image Image2 
      Height          =   480
      Left            =   4080
      Picture         =   "lb1.frx":0CC6
      Top             =   960
      Width           =   480
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   4080
      Picture         =   "lb1.frx":1108
      Top             =   360
      Width           =   480
   End
   Begin VB.Image imgPicture 
      BorderStyle     =   1  'Fixed Single
      Height          =   2895
      Left            =   1920
      Stretch         =   -1  'True
      Top             =   360
      Width           =   1935
   End
End
Attribute VB_Name = "frmImages"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

