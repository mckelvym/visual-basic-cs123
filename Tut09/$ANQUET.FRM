VERSION 5.00
Begin VB.Form frmBanquet 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Banquet Room"
   ClientHeight    =   5070
   ClientLeft      =   1125
   ClientTop       =   1785
   ClientWidth     =   7215
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   7215
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   6495
      Left            =   240
      TabIndex        =   3
      Top             =   0
      Width           =   3375
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Table 1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   2895
         Left            =   840
         TabIndex        =   5
         Top             =   360
         Width           =   1695
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   0
         Left            =   120
         Top             =   360
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   1
         Left            =   120
         Top             =   960
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   2
         Left            =   120
         Top             =   1560
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   3
         Left            =   120
         Top             =   2160
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   4
         Left            =   120
         Top             =   2760
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   5
         Left            =   2760
         Top             =   360
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   6
         Left            =   2760
         Top             =   960
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   7
         Left            =   2760
         Top             =   1560
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   8
         Left            =   2760
         Top             =   2160
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   9
         Left            =   2760
         Top             =   2760
         Width           =   510
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Table 3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   3135
         Left            =   840
         TabIndex        =   4
         Top             =   3360
         Width           =   1695
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   20
         Left            =   120
         Top             =   3480
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   21
         Left            =   120
         Top             =   4080
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   22
         Left            =   120
         Top             =   4680
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   23
         Left            =   120
         Top             =   5280
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   24
         Left            =   120
         Top             =   5880
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   25
         Left            =   2760
         Top             =   3480
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   26
         Left            =   2760
         Top             =   4080
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   27
         Left            =   2760
         Top             =   4680
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   28
         Left            =   2760
         Top             =   5280
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   29
         Left            =   2760
         Top             =   5880
         Width           =   510
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   6495
      Left            =   5880
      TabIndex        =   0
      Top             =   0
      Width           =   3495
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Table 2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   2895
         Left            =   840
         TabIndex        =   2
         Top             =   360
         Width           =   1695
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   10
         Left            =   120
         Top             =   360
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   11
         Left            =   120
         Top             =   960
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   12
         Left            =   120
         Top             =   1560
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   13
         Left            =   120
         Top             =   2160
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   14
         Left            =   120
         Top             =   2760
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   15
         Left            =   2760
         Top             =   360
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   16
         Left            =   2760
         Top             =   960
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   17
         Left            =   2760
         Top             =   1560
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   18
         Left            =   2760
         Top             =   2160
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   19
         Left            =   2760
         Top             =   2760
         Width           =   510
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Table 4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   3015
         Left            =   840
         TabIndex        =   1
         Top             =   3360
         Width           =   1695
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   30
         Left            =   120
         Top             =   3480
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   31
         Left            =   120
         Top             =   4080
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   32
         Left            =   120
         Top             =   4680
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   33
         Left            =   120
         Top             =   5280
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   34
         Left            =   120
         Top             =   5880
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   35
         Left            =   2760
         Top             =   3480
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   36
         Left            =   2760
         Top             =   4080
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   37
         Left            =   2760
         Top             =   4680
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   38
         Left            =   2760
         Top             =   5280
         Width           =   510
      End
      Begin VB.Image imgSeat 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   510
         Index           =   39
         Left            =   2760
         Top             =   5880
         Width           =   510
      End
   End
   Begin VB.Image imgSmile 
      Appearance      =   0  'Flat
      Height          =   480
      Left            =   4560
      Picture         =   "banquet.frx":0000
      Top             =   300
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmBanquet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Unload(Cancel As Integer)
    Unload frmGuest
End Sub


Private Sub mnuFileExit_Click()
    Unload frmBanquet
End Sub


