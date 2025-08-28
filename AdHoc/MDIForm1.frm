VERSION 5.00
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H8000000C&
   Caption         =   "MDIForm1"
   ClientHeight    =   7425
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   9165
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture3 
      Align           =   1  'Align Top
      Height          =   2880
      Left            =   0
      ScaleHeight     =   2820
      ScaleWidth      =   9105
      TabIndex        =   5
      Top             =   3015
      Width           =   9165
      Begin TestSelections.ctlGetProdSelections ctlGetProdSelections1 
         Height          =   2655
         Left            =   240
         TabIndex        =   6
         Top             =   120
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   4683
      End
   End
   Begin VB.PictureBox Picture2 
      Align           =   2  'Align Bottom
      Height          =   1320
      Left            =   0
      ScaleHeight     =   1260
      ScaleWidth      =   9105
      TabIndex        =   2
      Top             =   6105
      Width           =   9165
      Begin VB.CommandButton cmdShowWhere 
         Caption         =   "Show"
         Height          =   375
         Index           =   1
         Left            =   6360
         TabIndex        =   7
         Top             =   120
         Width           =   735
      End
      Begin VB.CommandButton cmdShowWhere 
         Caption         =   "Show"
         Height          =   375
         Index           =   0
         Left            =   5520
         TabIndex        =   4
         Top             =   120
         Width           =   735
      End
      Begin VB.TextBox txtW 
         Height          =   1215
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   3
         Top             =   0
         Width           =   5295
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   3015
      Left            =   0
      ScaleHeight     =   2955
      ScaleWidth      =   9105
      TabIndex        =   0
      Top             =   0
      Width           =   9165
      Begin TestSelections.ctlGetCustSelections ctlGetCustSelections1 
         Height          =   2775
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   4895
      End
   End
   Begin VB.Menu menTest 
      Caption         =   "Test"
      Begin VB.Menu menTestCust 
         Caption         =   "Customer"
      End
      Begin VB.Menu menTestProd 
         Caption         =   "Product"
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdShowWhere_Click(Index As Integer)
    If Index = 0 Then
        Me.txtW = Me.ctlGetCustSelections1.WhereClause
    Else
        Me.txtW = Me.ctlGetProdSelections1.WhereClause
    End If
End Sub
Private Sub MDIForm_Load()
    Me.ctlGetCustSelections1.ConnectionString = _
        "PROVIDER=MSDASQL;DSN=ODW;UID=;PWD=;"
    Me.ctlGetProdSelections1.ConnectionString = _
        "PROVIDER=MSDASQL;DSN=ODW;UID=;PWD=;"
End Sub

Private Sub menTestCust_Click()
'    frmSelTest.Show
End Sub
Private Sub menTestProd_Click()
'    frmSelTest2.Show
End Sub
