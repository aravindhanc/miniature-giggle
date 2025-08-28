VERSION 5.00
Begin VB.Form frmTest1 
   Caption         =   "Test1"
   ClientHeight    =   2880
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7665
   LinkTopic       =   "Form1"
   ScaleHeight     =   2880
   ScaleWidth      =   7665
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdKill 
      Caption         =   "K"
      Height          =   255
      Index           =   3
      Left            =   7080
      TabIndex        =   31
      Top             =   2040
      Width           =   255
   End
   Begin VB.CommandButton cmdKill 
      Caption         =   "K"
      Height          =   255
      Index           =   2
      Left            =   7080
      TabIndex        =   30
      Top             =   1800
      Width           =   255
   End
   Begin VB.CommandButton cmdKill 
      Caption         =   "K"
      Height          =   255
      Index           =   1
      Left            =   7080
      TabIndex        =   29
      Top             =   1560
      Width           =   255
   End
   Begin VB.CommandButton cmdKill 
      Caption         =   "K"
      Height          =   255
      Index           =   0
      Left            =   7080
      TabIndex        =   28
      Top             =   1320
      Width           =   255
   End
   Begin VB.TextBox txtTHID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   3
      Left            =   5760
      TabIndex        =   27
      Top             =   2040
      Width           =   1095
   End
   Begin VB.TextBox txtPRID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   3
      Left            =   4560
      TabIndex        =   26
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtTHID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   2
      Left            =   5760
      TabIndex        =   25
      Top             =   1800
      Width           =   1095
   End
   Begin VB.TextBox txtPRID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   2
      Left            =   4560
      TabIndex        =   24
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox txtTHID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   1
      Left            =   5760
      TabIndex        =   23
      Top             =   1560
      Width           =   1095
   End
   Begin VB.TextBox txtPRID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   1
      Left            =   4560
      TabIndex        =   22
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtTH 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   3
      Left            =   3360
      TabIndex        =   21
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtTH 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   2
      Left            =   3360
      TabIndex        =   20
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox txtTH 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   1
      Left            =   3360
      TabIndex        =   19
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtPR 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   3
      Left            =   2160
      TabIndex        =   18
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtPR 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   2
      Left            =   2160
      TabIndex        =   17
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox txtPR 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   1
      Left            =   2160
      TabIndex        =   16
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtTHID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   0
      Left            =   5760
      TabIndex        =   15
      Top             =   1320
      Width           =   1095
   End
   Begin VB.TextBox txtPRID 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   0
      Left            =   4560
      TabIndex        =   14
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox txtTH 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   0
      Left            =   3360
      TabIndex        =   13
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox txtPR 
      Alignment       =   1  'Right Justify
      Height          =   285
      Index           =   0
      Left            =   2160
      TabIndex        =   12
      Top             =   1320
      Width           =   1215
   End
   Begin VB.TextBox txtPN 
      Height          =   285
      Index           =   3
      Left            =   0
      TabIndex        =   11
      Top             =   2040
      Width           =   2175
   End
   Begin VB.TextBox txtPN 
      Height          =   285
      Index           =   2
      Left            =   0
      TabIndex        =   10
      Top             =   1800
      Width           =   2175
   End
   Begin VB.TextBox txtPN 
      Height          =   285
      Index           =   1
      Left            =   0
      TabIndex        =   9
      Top             =   1560
      Width           =   2175
   End
   Begin VB.TextBox txtPN 
      Height          =   285
      Index           =   0
      Left            =   0
      TabIndex        =   8
      Top             =   1320
      Width           =   2175
   End
   Begin VB.TextBox txtPrgName 
      Height          =   525
      Left            =   1680
      TabIndex        =   1
      Text            =   "calc.exe"
      Top             =   120
      Width           =   3255
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "Create Subprocess"
      Height          =   495
      Index           =   0
      Left            =   5040
      TabIndex        =   0
      Top             =   120
      Width           =   2055
   End
   Begin VB.Label Label2 
      Caption         =   "ThreadID"
      Height          =   255
      Index           =   4
      Left            =   5760
      TabIndex        =   7
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "ProcessID"
      Height          =   255
      Index           =   3
      Left            =   4560
      TabIndex        =   6
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Thread"
      Height          =   255
      Index           =   2
      Left            =   3480
      TabIndex        =   5
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Program"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Process"
      Height          =   255
      Index           =   0
      Left            =   2280
      TabIndex        =   3
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Program"
      Height          =   255
      Left            =   0
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "frmTest1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub cmdGo_Click(Index As Integer)
    Select Case Index
        Case 0
            CreateSon Me.txtPrgName
    End Select
    UpdateDisplay
End Sub
Private Sub cmdKill_Click(Index As Integer)
    Dim l       As Long
    l = CLng(Index)
    KillSon l
    UpdateDisplay
End Sub
Private Sub Form_Load()
    Dim i   As Long
    NewSonProcessArray 4
    For i = 0 To gCPC_maxSons - 1
        Me.cmdKill(i).Enabled = False
    Next i
    Me.txtPrgName = "calc.exe"
End Sub
Private Sub UpdateDisplay()
    Dim i   As Long
    For i = 0 To gCPC_maxSons - 1
        Me.txtPN(i) = gCP_strProgN(i)
        Me.txtPR(i) = gCP_lhProcess(i)
        Me.txtPRID(i) = gCP_ldwProcessID(i)
        Me.txtTH(i) = gCP_lhThread(i)
        Me.txtTHID(i) = gCP_ldwThreadID(i)
        If gCP_lhProcess(i) > 0 Then
            Me.cmdKill(i).Enabled = True
        Else
            Me.cmdKill(i).Enabled = False
        End If
    Next i
End Sub
Private Sub txtPN_Click(Index As Integer)
    Dim l   As Long
    Dim sts As Long
    Dim x   As String
    l = Index
    If gCP_lhProcess(l) > 0 Then
        If Not IsProcessRunning(gCP_lhProcess(l)) Then
            x = "Finished."
            KillSon l
            UpdateDisplay
        Else
            x = "Running."
        End If
        MsgBox x
    End If
End Sub
