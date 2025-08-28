VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmBankReconcil 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Bank Reconciliation"
   ClientHeight    =   5280
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5010
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5280
   ScaleWidth      =   5010
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   4
      Left            =   1920
      TabIndex        =   15
      Top             =   2880
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   2
      Left            =   1920
      TabIndex        =   9
      Top             =   1680
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   3
      Left            =   1920
      TabIndex        =   11
      Top             =   2040
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H00FF0000&
      Height          =   255
      Index           =   1
      Left            =   1920
      TabIndex        =   13
      Top             =   2400
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   1920
      TabIndex        =   7
      Top             =   1320
      Width           =   2040
   End
   Begin MSComCtl2.DTPicker dtItem 
      Height          =   315
      Left            =   1920
      TabIndex        =   5
      Top             =   840
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd MMM yyyy"
      Format          =   52232195
      CurrentDate     =   36851
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   5010
      TabIndex        =   25
      Top             =   4665
      Width           =   5010
      Begin VB.CommandButton Command1 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   0
         Left            =   3600
         TabIndex        =   24
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Ne&xt >>"
         Height          =   375
         Index           =   1
         Left            =   2280
         TabIndex        =   23
         Top             =   120
         Width           =   1215
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         Index           =   0
         X1              =   0
         X2              =   5040
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         BorderColor     =   &H8000000E&
         Index           =   1
         X1              =   0
         X2              =   5040
         Y1              =   15
         Y2              =   15
      End
   End
   Begin VB.ComboBox cmbJour 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   3240
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Caption         =   "Sort Checks"
      Height          =   615
      Left            =   600
      TabIndex        =   20
      Top             =   3960
      Width           =   4215
      Begin VB.OptionButton Opt 
         Caption         =   "by Date"
         Height          =   255
         Index           =   1
         Left            =   2640
         TabIndex        =   22
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton Opt 
         Caption         =   "by Deposit / Check Number"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   21
         Top             =   240
         Value           =   -1  'True
         Width           =   2415
      End
   End
   Begin VB.TextBox Text1 
      Height          =   255
      Index           =   5
      Left            =   1920
      TabIndex        =   19
      Top             =   3600
      Width           =   2055
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   2895
   End
   Begin VB.ComboBox cboAcctNum 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   2895
   End
   Begin VB.Label lbl 
      Caption         =   "+"
      Height          =   255
      Index           =   3
      Left            =   4080
      TabIndex        =   29
      Top             =   2400
      Width           =   135
   End
   Begin VB.Label lbl 
      Caption         =   "-"
      Height          =   255
      Index           =   2
      Left            =   4080
      TabIndex        =   28
      Top             =   2040
      Width           =   135
   End
   Begin VB.Label lbl 
      Caption         =   "+"
      Height          =   255
      Index           =   1
      Left            =   4080
      TabIndex        =   27
      Top             =   1320
      Width           =   135
   End
   Begin VB.Label lbl 
      Caption         =   "+"
      Height          =   255
      Index           =   0
      Left            =   4080
      TabIndex        =   26
      Top             =   1680
      Width           =   135
   End
   Begin VB.Label Label1 
      Caption         =   "Adjust&ments/Charges:"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   14
      Top             =   2880
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "&Outstanding Checks:"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   10
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Deposits in &Transit:"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   8
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "GL Account  Balance:"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   12
      Top             =   2400
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Ending Ban&k Balance:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   6
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Adju&sting Journal:"
      Height          =   255
      Index           =   9
      Left            =   120
      TabIndex        =   16
      Top             =   3240
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Adju&sting Account #:"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   18
      Top             =   3600
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "&Account to Reconcile:"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Statement &Date:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Width           =   1335
   End
End
Attribute VB_Name = "frmBankReconcil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Integer

Private Sub cboAcctNum_Click()

    If Loading Then Exit Sub
    
    Call loadBal
    
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$
Dim Snap() As Recordset

    cboAcctNum.clear
    txtSQL$ = "SELECT DISTINCT 0, account_number + ' - ' + description FROM gl"
    txtSQL$ = txtSQL$ & " WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND active = 1"
    txtSQL$ = txtSQL$ & " AND LEN(RTRIM(bank_account_no)) > 0"
    txtSQL$ = txtSQL$ & " AND bank_account_no NOT IN ('None', 'Not for use')"
    Call LoadBox(gDB, Snap(), cboAcctNum, txtSQL$, -1)
 
    cmbJour.clear
    txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'G' ORDER BY journal_code"
    Call LoadBox(gDB(), Snap(), cmbJour, txtSQL, 0)
    
End Sub

Private Sub Command1_Click(Index As Integer)

    Select Case Index
    Case 0:
        Unload Me

    Case 1:
        If cboAcctNum.ListIndex < 0 Then
            MsgBox "Please Select an account to reconcile", vbOKOnly
            Exit Sub
        ElseIf Val(Text1(4).text) <> 0 Then
            If Len(Trim(Text1(5).text)) <= 0 Then
                MsgBox "Please enter an Account # for the Adjustment.", vbOKOnly, "Please"
                Exit Sub
            End If
        End If
        
        Load frmBankReconcilDet
        frmBankReconcilDet.lblBalance(0).Tag = cmbComp.ItemData(cmbComp.ListIndex)
        frmBankReconcilDet.lblBalance(1).Tag = left(cboAcctNum.text, InStr(cboAcctNum.text, "-") - 1)
        frmBankReconcilDet.lblBalance(2).Tag = Trim(Text1(0).text) 'date
        frmBankReconcilDet.lblBalance(6).Tag = Trim(Text1(3).text) 'adjustment
        frmBankReconcilDet.lblBalance(23).Tag = Trim(Text1(4).text) 'adj acct #
        If cmbJour.text <> "" Then
            frmBankReconcilDet.lblBalance(12).Tag = left(cmbJour.text, InStr(cmbJour.text, "-") - 1) 'journal code   '
        End If
        gCHANGE = False
        frmBankReconcilDet.Show vbModal
        If gCHANGE = True Then
            Unload Me
        End If
       
    End Select

End Sub

Private Sub dtItem_Click()

    If Loading Then Exit Sub
    
    Call cboAcctNum_Click
    
End Sub


Private Sub Form_Load()
Dim Snap() As Recordset
Dim txtSQL$
    
    Loading = True
    
    Call PlaceForm(Me)
    
    dtItem.Value = Now
    
    'Load cmbComp
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(gDB(), Snap(), cmbComp, txtSQL, -1)
    
    Loading = False
    
End Sub

Private Sub Text1_GotFocus(Index As Integer)

    'select text on focus
    Text1(Index).SelStart = 0
    Text1(Index).SelLength = Len(Text1(Index))
    
End Sub

Private Sub Text1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    Select Case Index
    Case 1, 2, 3
        KeyCode = 0
    End If
    
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case Index
    Case 1, 2, 3
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text1_LostFocus(Index As Integer)

    Select Case Index
    Case 0, 4:
        If IsNumeric(Text1(Index).text) = True Then
            Text1(Index).text = Format(Text1(Index).text, "$#,##0.00;-###0.00")
        End If

    End Select
   
End Sub

Private Sub loadBal()
Dim txtSQL$
Dim Snap() As Recordset

    If cboAcctNum.ListIndex > -1 Then
        txtSQL$ = "SELECT beg_bal FROM balance "
        txtSQL$ = txtSQL$ & "WHERE month = " & Month(dtItem.Value) & " AND balance_type = 'A' "
        txtSQL$ = txtSQL$ & "AND account_number = '" & left(cboAcctNum.text, InStr(cboAcctNum.text, "-") - 1) & "' "
        txtSQL$ = txtSQL$ & "AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
        txtSQL$ = txtSQL$ & " AND fiscal_year = '" & Year(dtItem.Value) & "'"
        If ATTEMPT(gDB(), Snap(), QUERY, txtSQL$) > 0 Then
            Text1(1).text = Format(Snap(0)("beg_bal"), "$#,##0.00;-###0.00")
        End If
        
        txtSQL$ = "SELECT SUM(debit_sum), SUM(credit_sum), trans_type FROM transaction_rec_view WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND rec_status <> 'R' AND transaction_date < '" & DateAdd("d", 1, FormatDateTime(dtItem.Value, vbShortDate)) & "' GROUP BY trans_type"
        If ATTEMPT(gDB(), Snap(), QUERY, txtSQL$) > 0 Then
            Do Until Snap(0).EOF
                If Format(Snap(0)("trans_type")) = "D" Then     'Deposits in Transit
                    Text1(2).text = Format(Val(Format(Snap(0).Fields(0).Value)) - Val(Format(Snap(0).Fields(1).Value)), "$#,##0.00;-###0.00")
                ElseIf Format(Snap(0)("trans_type")) = "P" Then     'Outstanding Checks
                    Text1(3).text = Format(Val(Format(Snap(0).Fields(1).Value)) - Val(Format(Snap(0).Fields(0).Value)), "$#,##0.00;-###0.00")
                End If
                Snap(0).MoveNext
            Loop
        End If
    End If
    
    
End Sub
