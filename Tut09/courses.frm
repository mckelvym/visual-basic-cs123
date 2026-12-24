VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmCollege 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "College Application"
   ClientHeight    =   4275
   ClientLeft      =   1170
   ClientTop       =   1845
   ClientWidth     =   7260
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4275
   ScaleWidth      =   7260
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   360
      TabIndex        =   10
      Top             =   240
      Width           =   6495
      Begin MSAdodcLib.Adodc Adodc1 
         Height          =   375
         Left            =   720
         Top             =   1800
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   661
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   1
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   $"courses.frx":0000
         OLEDBString     =   $"courses.frx":0087
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "select * from tblPatron order by fldSeat"
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.TextBox txtID 
         DataField       =   "fldSeat"
         DataSource      =   "Adodc1"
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
         Left            =   720
         MaxLength       =   8
         TabIndex        =   1
         Top             =   360
         Width           =   1575
      End
      Begin VB.TextBox txtTitle 
         DataField       =   "fldName"
         DataSource      =   "Adodc1"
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
         Left            =   720
         MaxLength       =   30
         TabIndex        =   3
         Top             =   960
         Width           =   2895
      End
      Begin VB.TextBox txtCredits 
         DataField       =   "fldPhone"
         DataSource      =   "Adodc1"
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
         Left            =   4440
         MaxLength       =   1
         TabIndex        =   5
         Top             =   960
         Width           =   495
      End
      Begin VB.TextBox txtGrade 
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
         Left            =   5880
         MaxLength       =   1
         TabIndex        =   7
         Top             =   960
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&ID:"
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
         Left            =   120
         TabIndex        =   0
         Top             =   360
         Width           =   240
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Title:"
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
         Left            =   120
         TabIndex        =   2
         Top             =   960
         Width           =   435
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Credits:"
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
         Left            =   3720
         TabIndex        =   4
         Top             =   960
         Width           =   675
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Grade:"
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
         Left            =   5160
         TabIndex        =   6
         Top             =   960
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   360
      TabIndex        =   11
      Top             =   2880
      Width           =   6495
      Begin VB.CommandButton cmdFind 
         Caption         =   "Find &Record"
         Height          =   495
         Left            =   3360
         TabIndex        =   9
         Top             =   360
         Width           =   1695
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete Record"
         Height          =   495
         Left            =   1560
         TabIndex        =   8
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileRefresh 
         Caption         =   "&Refresh"
         Shortcut        =   ^R
      End
      Begin VB.Menu Hyphen1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
End
Attribute VB_Name = "frmCollege"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdFind_Click()
    Dim strFind As String
    strFind = InputBox("Enter the course ID")
    'Adodc1.RecordSource = "select * from tblPatron where fldSeat = " & Val(strFind)
    Adodc1.Recordset.Filter = "fldSeat = " & Val(strFind)
    'Adodc1.Refresh
End Sub

Private Sub Form_Load()
    frmCollege.Top = (Screen.Height - frmCollege.Height) / 2
    frmCollege.Left = (Screen.Width - frmCollege.Width) / 2
End Sub

Private Sub mnuFileExit_Click()
    Unload frmCollege
End Sub

Private Sub mnuFileRefresh_Click()
    Adodc1.RecordSource = "select * from tblPatron order by fldSeat"
    Adodc1.Refresh
End Sub

Private Sub txtGrade_GotFocus()
    txtGrade.SelStart = 0
    txtGrade.SelLength = Len(txtGrade.Text)
End Sub
Private Sub txtCredits_GotFocus()
    txtCredits.SelStart = 0
    txtCredits.SelLength = Len(txtCredits.Text)
End Sub
Private Sub txtID_GotFocus()
    txtID.SelStart = 0
    txtID.SelLength = Len(txtID.Text)
End Sub
Private Sub txtTitle_GotFocus()
    txtTitle.SelStart = 0
    txtTitle.SelLength = Len(txtTitle.Text)
End Sub
