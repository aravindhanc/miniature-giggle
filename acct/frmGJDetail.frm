VERSION 5.00
Begin VB.Form frmGJDetail 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Transaction"
   ClientHeight    =   3135
   ClientLeft      =   2640
   ClientTop       =   2460
   ClientWidth     =   5955
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3135
   ScaleWidth      =   5955
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnsel 
      Caption         =   "&OK"
      Height          =   375
      Index           =   0
      Left            =   3480
      TabIndex        =   14
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton btnsel 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   1
      Left            =   4680
      TabIndex        =   15
      Top             =   2640
      Width           =   975
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   4320
      MaxLength       =   50
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   2160
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   1440
      MaxLength       =   50
      TabIndex        =   11
      Top             =   2160
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   1440
      MaxLength       =   10
      TabIndex        =   5
      Top             =   720
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   4080
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   240
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   1200
      MaxLength       =   50
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   240
      Width           =   1305
   End
   Begin VB.ComboBox cmbDesc 
      Height          =   315
      Left            =   1440
      TabIndex        =   9
      Tag             =   "description"
      Text            =   "cmbDesc"
      Top             =   1680
      Width           =   4215
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   1440
      TabIndex        =   7
      Tag             =   "account_number"
      Text            =   "cmbAcct"
      Top             =   1200
      Width           =   4215
   End
   Begin VB.Label lblCur 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   17
      Top             =   2160
      Width           =   495
   End
   Begin VB.Label lblCur 
      Alignment       =   1  'Right Justify
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   16
      Top             =   2160
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Account:"
      Height          =   255
      Index           =   3
      Left            =   600
      TabIndex        =   6
      Top             =   1200
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Transaction:"
      Height          =   255
      Index           =   1
      Left            =   3000
      TabIndex        =   2
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Split Number:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Description:"
      Height          =   255
      Index           =   4
      Left            =   480
      TabIndex        =   8
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "A&mount:"
      Height          =   255
      Index           =   5
      Left            =   720
      TabIndex        =   10
      Top             =   2160
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Amount:"
      Height          =   255
      Index           =   6
      Left            =   3600
      TabIndex        =   12
      Top             =   2160
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Reference"
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   4
      Top             =   720
      Width           =   855
   End
End
Attribute VB_Name = "frmGJDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean
Dim fx      As Integer

Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
    i = cmbAcct.Text
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM gl WHERE account_number LIKE '" & FixQuote(i) & "%' AND company_code =" & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
End Sub
Private Sub LoadAcct()
Dim txtSQL$
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no FROM gl where company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND active = 1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
End Sub
Private Sub btnsel_Click(Index As Integer)
    Select Case Index
    Case 0:     'save
        If cmbAcct.ListIndex = -1 Then
            MsgBox ("You must enter an account number before recording.")
            cmbAcct.SetFocus
            Exit Sub
        End If
        gCHANGEITEM = True
        Me.Hide
    Case 1:     'cancel
        Unload Me
    End Select
    
End Sub
Private Sub cmbAcct_Click()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmbAcct_LostFocus
End Sub
Private Sub cmbAcct_LostFocus()
    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        SelectAcct
        cmbAcct.SetFocus
        SendKeys "{DOWN}"
    End If
End Sub
Private Sub cmbDesc_Change()
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub cmdAudit_Click()
Dim txtSQL$
    If Len(txtItem(2).Text) < 1 Then
        txtItem(2).SetFocus
        Exit Sub
    End If
        txtSQL = "SELECT customer_id, name, group_name FROM trip_header_view1 WHERE trip_id = " & txtItem(2).Text
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            cmbDesc.clear
            cmbDesc.AddItem "Full Pay - " & RECSET(0).fields(2).Value & " - " & Format(Now, "Short Date")
            cmbDesc.AddItem "Deposit - " & RECSET(0).fields(2).Value & " - " & Format(Now, "Short Date")
            cmbDesc.ListIndex = 0
        Else
            Call MsgBox("Booking not found, try again.", vbOKOnly, GetAppTitle)
            txtItem(2).Text = ""
            txtItem(2).SetFocus
        End If
    
        txtSQL = "SELECT net FROM transaction_file WHERE transaction_number = " & txtItem(2).Text
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 And gMODIFYITEM = False Then
            txtItem(4).Text = RECSET(0).fields(0).Value
            txtItem_LostFocus (4)
        Else
            Call MsgBox("Transaction not found, try again.", vbOKOnly, GetAppTitle)
            txtItem(2).Text = ""
            txtItem(2).SetFocus
        End If
End Sub
Private Sub Form_Activate()
    If Loading Then
        If lbl(0).Tag = "Debit" Then
            txtItem(1).Text = "Debit"
            txtItem(1).Tag = "D"
        ElseIf lbl(0).Tag = "Credit" Then
            txtItem(1).Text = "Credit"
            txtItem(1).Tag = "C"
        End If
        lblCur(0).Caption = lblCur(0).Tag
        lblCur(1).Caption = lblCur(1).Tag
        Loading = False
    End If
End Sub
Private Sub Form_Load()
    Loading = True
    fx = LoadedFormIndex("frmGenJour")
    gMODIFYITEM = False
    cmbDesc.clear
    Call LoadAcct
End Sub
Private Sub optApply_Click(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub optBooking_Click(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Not Loading Then btnsel(0).enabled = True
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 4 Then
        If KeyAscii = 13 Then
            txtItem_LostFocus (4)
        End If
    ElseIf Index = 5 Then
        KeyAscii = 0
    Else
        If Index = 0 Then
            KeyAscii = 0
        End If
    End If
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
Dim Amt As Double
Dim cur As Double
    If Index = 4 Then
        If Not IsNumeric(txtItem(4).Text) Then
            'MsgBox ("Amount must be numeric.")
            Exit Sub
        Else
            Amt = txtItem(4).Text
            cur = lbl(3).Tag
            txtItem(4).Text = Format(txtItem(4).Text, "###0.00;-###0.00")
            txtItem(5).Text = Format(Amt / cur, "###0.00;-###0.00")
        End If
    End If
End Sub
