VERSION 5.00
Begin VB.Form frmCRDebug 
   Caption         =   "Crystal Param Debug"
   ClientHeight    =   5655
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7485
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   7485
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdQuit 
      Caption         =   "Quit report"
      Height          =   375
      Left            =   3720
      TabIndex        =   11
      Top             =   5160
      Width           =   1215
   End
   Begin VB.CommandButton cmdCont 
      Caption         =   "Continue"
      Height          =   375
      Left            =   5760
      TabIndex        =   10
      Top             =   5160
      Width           =   975
   End
   Begin VB.TextBox txtF 
      Height          =   1245
      Index           =   4
      Left            =   1800
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   8
      Top             =   3720
      Width           =   5535
   End
   Begin VB.TextBox txtF 
      Height          =   1245
      Index           =   3
      Left            =   1800
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   6
      Top             =   2400
      Width           =   5535
   End
   Begin VB.TextBox txtF 
      Height          =   1245
      Index           =   2
      Left            =   1800
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   4
      Top             =   1080
      Width           =   5535
   End
   Begin VB.TextBox txtF 
      Height          =   285
      Index           =   1
      Left            =   1800
      TabIndex        =   2
      Top             =   720
      Width           =   5535
   End
   Begin VB.TextBox txtF 
      Height          =   285
      Index           =   0
      Left            =   1800
      TabIndex        =   0
      Top             =   360
      Width           =   5535
   End
   Begin VB.Label Label1 
      Caption         =   "Parameters"
      Height          =   495
      Index           =   4
      Left            =   120
      TabIndex        =   9
      Top             =   3720
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Selection Group Formula"
      Height          =   495
      Index           =   3
      Left            =   120
      TabIndex        =   7
      Top             =   2400
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Selection Formula"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Report Filename"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Report Title"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
End
Attribute VB_Name = "frmCRDebug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim osp As VB6MousePointer

Private Sub cmdCont_Click()
    crxDebug_abort = False
    crx_NewForm = Me.txtF(2)
    Unload Me
End Sub
Private Sub cmdQuit_Click()
    crxDebug_abort = True
    Unload Me
End Sub
Private Sub Form_Load()
    osp = GetMousePointer
    SetMousePointer vb6Default
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SetMousePointer osp
End Sub
