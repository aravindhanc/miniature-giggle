VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmModTour 
   Caption         =   "Modify Package"
   ClientHeight    =   3120
   ClientLeft      =   75
   ClientTop       =   405
   ClientWidth     =   4365
   LinkTopic       =   "Form1"
   ScaleHeight     =   3120
   ScaleWidth      =   4365
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker dtpTime 
      Height          =   285
      Index           =   0
      Left            =   1440
      TabIndex        =   3
      Top             =   1440
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   503
      _Version        =   393216
      Format          =   65536002
      CurrentDate     =   38183
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Cancel"
      Height          =   375
      Index           =   1
      Left            =   3120
      TabIndex        =   7
      Top             =   2640
      Width           =   735
   End
   Begin VB.CommandButton cmdMain 
      Caption         =   "Save"
      Height          =   375
      Index           =   0
      Left            =   2280
      TabIndex        =   6
      Top             =   2640
      Width           =   735
   End
   Begin VB.TextBox txt 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Index           =   5
      Left            =   2880
      TabIndex        =   9
      Top             =   960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   4
      Left            =   1440
      TabIndex        =   4
      Top             =   1800
      Width           =   1095
   End
   Begin VB.TextBox txt 
      BackColor       =   &H0000FFFF&
      Height          =   285
      Index           =   3
      Left            =   2880
      TabIndex        =   8
      Top             =   600
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   2
      Left            =   1440
      TabIndex        =   2
      Top             =   1080
      Width           =   1095
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   1
      Left            =   1440
      TabIndex        =   1
      Top             =   600
      Width           =   1095
   End
   Begin VB.TextBox txt 
      Height          =   285
      Index           =   0
      Left            =   1440
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtpTime 
      Height          =   285
      Index           =   1
      Left            =   1440
      TabIndex        =   5
      Top             =   2160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   503
      _Version        =   393216
      Format          =   65536002
      CurrentDate     =   38183
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000005&
      X1              =   0
      X2              =   4680
      Y1              =   2535
      Y2              =   2535
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000010&
      X1              =   0
      X2              =   4680
      Y1              =   2520
      Y2              =   2520
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "End Time:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   15
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "End Day:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   14
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Start Time:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   13
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Start Day:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   12
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Last Group:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   11
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Frist Group:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   10
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmModTour"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim change      As Boolean
Dim Loading     As Boolean


Private Sub cmdMain_Click(Index As Integer)
    Select Case Index:
    Case 0:
        txt(0).Tag = 1
        Me.Hide
        Me.txt(3) = Format(Me.dtpTime(0), "hh:mm")
        Me.txt(5) = Format(Me.dtpTime(1), "hh:mm")
    Case 1:
       Me.Hide
    End Select
End Sub
Private Sub Form_Activate()
    txt(0).Tag = 0
    Loading = False
End Sub
Private Sub Form_Load()
    Loading = True
End Sub
Private Sub txt_Change(Index As Integer)
    If Loading Then Exit Sub
    change = True
End Sub
Private Sub txt_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
        Case 0, 1, 2, 4
            KeyAscii = cv.IntChar(KeyAscii)
    End Select
End Sub
