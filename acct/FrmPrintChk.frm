VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPrintChk 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cheque Printing"
   ClientHeight    =   4920
   ClientLeft      =   60
   ClientTop       =   915
   ClientWidth     =   6300
   ClipControls    =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Source
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4920
   ScaleWidth      =   6300
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Company"
   Begin VB.CommandButton btn 
      Caption         =   "Pos&t Cheques"
      Height          =   375
      Index           =   1
      Left            =   2640
      TabIndex        =   7
      Top             =   3960
      Width           =   1560
   End
   Begin VB.CommandButton btn 
      Caption         =   "&Cancel"
      Height          =   375
      Index           =   4
      Left            =   5040
      TabIndex        =   10
      Top             =   4440
      Width           =   1200
   End
   Begin VB.CommandButton btn 
      Caption         =   "P&rint Cheques"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   3960
      Width           =   1560
   End
   Begin VB.CommandButton btn 
      Caption         =   "List Transactions (Internal)"
      Height          =   375
      Index           =   2
      Left            =   120
      TabIndex        =   8
      Top             =   4440
      Width           =   2400
   End
   Begin VB.CommandButton btn 
      Caption         =   "List Transactions (External)"
      Height          =   375
      Index           =   3
      Left            =   2640
      TabIndex        =   9
      Top             =   4440
      Width           =   2280
   End
   Begin VB.ComboBox cmbBankAcct 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2400
      Width           =   4095
   End
   Begin VB.TextBox txtChqNum 
      BackColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   1800
      MaxLength       =   50
      TabIndex        =   5
      Top             =   3360
      Width           =   2385
   End
   Begin VB.ComboBox cmbBatch 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1920
      Width           =   4095
   End
   Begin VB.OptionButton opt 
      Caption         =   "Batch"
      Height          =   255
      Index           =   1
      Left            =   3240
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   1560
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.OptionButton opt 
      Caption         =   "Current &Transaction"
      Height          =   255
      Index           =   0
      Left            =   840
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   1560
      Value           =   -1  'True
      Visible         =   0   'False
      Width           =   1815
   End
   Begin MSComCtl2.DTPicker dtPick 
      Height          =   300
      Left            =   1800
      TabIndex        =   4
      Top             =   2880
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "d MMM yyyy"
      Format          =   62128131
      CurrentDate     =   36942
   End
   Begin VB.Label Label3 
      Caption         =   "IMPORTANT : HAMPTON OFFICE USE ONLY. When printing remember to select the correct printer (INS HP Laser 5N)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   1095
      Left            =   240
      TabIndex        =   15
      Top             =   240
      Width           =   5655
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   6240
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Bank Account:"
      Height          =   255
      Left            =   360
      TabIndex        =   14
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Release Date:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   3
      Left            =   360
      TabIndex        =   13
      Top             =   2910
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Batch# :"
      Height          =   255
      Left            =   840
      TabIndex        =   12
      Top             =   1920
      Width           =   735
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      Index           =   1
      X1              =   0
      X2              =   6120
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line1 
      Index           =   0
      X1              =   0
      X2              =   4560
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Beginning Cheque #:"
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   11
      Top             =   3405
      Width           =   1575
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "Print Cheques"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "P&ost Cheques"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   4
      End
   End
End
Attribute VB_Name = "frmPrintChk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub btn_Click(Index As Integer)
    Call flemnu_Click(Index)
End Sub

Private Sub cmbBatch_Click()
Dim txtSQL$
Dim postChq As Boolean

    If cmbBatch.ListIndex > -1 Then
        postChq = False
        txtSQL$ = "SELECT print_item_code FROM disbursement WHERE company_code = " & gCoID & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                If RECSET(0)("print_item_code") = "C" Then
                    postChq = True
                    Exit Do
                End If
                RECSET(0).MoveNext
            Loop
            If postChq Then
                flemnu(1).enabled = True
                btn(1).enabled = True
            Else
                flemnu(1).enabled = False
                btn(1).enabled = False
            End If
        End If
    End If
    
End Sub



Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim batch As Long
Dim dtl_leg As Integer
Dim frmTxt$
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String
    
    Select Case Index
    Case 0:    'Print
        If cmbBankAcct.ListIndex < 0 Then
            Call MsgBox("Bank Account must be selected.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        If Not IsNumeric(txtChqNum.Text) Then
            Call MsgBox("Cheque Numbers must be numeric.", vbOKOnly, GetAppTitle)
            txtChqNum.SetFocus
            Exit Sub
        End If
        
        If opt(0).Value = True Then 'current transaction
'
        Else 'Batch
            If cmbBatch.ListIndex >= 0 Then
                Call PrintCheques(cmbBatch.ItemData(cmbBatch.ListIndex), Index)
            End If
        End If
        
    Case 1:     'Post Cheques
        If opt(0).Value = True Then
'
        Else
            Call PostCheques(cmbBatch.ItemData(cmbBatch.ListIndex))
            If gCHANGE Then
                flemnu(1).enabled = False
                btn(1).enabled = False
            End If
        End If
        
    Case 2: 'Transaction List (Internal)
        If cmbBatch.ListIndex < 0 Then
            Call MsgBox("Enter a Batch number.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        frmTxt$ = "{company.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & Val(cmbBatch.ItemData(cmbBatch.ListIndex)) & " AND {disbursement_view1.paymethod} = 'C'"
        rptName = gRPTDIR & "Disb_Internal.rpt"
        rptTitle = "Detailed Cheque Transaction List For Batch# " & cmbBatch.ItemData(cmbBatch.ListIndex) & " (Internal Use Only)"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    Case 3: 'Transaction List (External)
        If cmbBatch.ListIndex < 0 Then
            Call MsgBox("Enter a Batch number.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        ReDim param(0)
        ReDim sort(0)
        ReDim subfrmTxt(0)
        frmGrpTxt = ""
        frmTxt$ = "{company.company_code} = " & gCoID & " AND {disbursement_view1.batch_no} = " & Val(cmbBatch.ItemData(cmbBatch.ListIndex)) & " AND {disbursement_view1.paymethod} = 'C'"
        rptName = gRPTDIR & "Disb_External.rpt"
        rptTitle = "Detailed Cheque Transaction List"
        Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    
    Case 4:     'close
        Unload Me
        Exit Sub
    
    End Select
    
End Sub
Private Sub Form_Activate()

    If Me.Tag <= 0 Then
        opt(0).Value = False
        opt(0).enabled = False
        opt(1).Value = True
    Else
        opt(0).Value = True
    End If
    Loading = False
    
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim txtSQL$

    Loading = True
    btn(1).enabled = False
    flemnu(1).enabled = False
    txtChqNum.Text = frmDisb.txtItem(5).Text
    dtPick.Format = dtpCustom
    dtPick.CustomFormat = gDateFmt
    dtPick.Value = Format(Now, gDateFmt)
End Sub

Private Sub opt_Click(Index As Integer)
Dim txtSQL$
Dim postChq As Boolean

    If Index = 0 Then
        cmbBatch.enabled = False
        If Me.Tag > 0 Then
            txtSQL$ = "SELECT transaction_file.journal_code + '-' + journal.description, open_item, cheque_MCO FROM journal, transaction_file WHERE (journal.journal_code = transaction_file.journal_code) AND transaction_file.company_code = " & gCoID & " AND transaction_number = " & Me.Tag & " ORDER by transaction_file.journal_code"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0).fields(1).Value = 0 Then
                    Call MsgBox("The cheque for this Transaction has already been printed [No " & RECSET(0).fields(2).Value & "].", vbOKOnly, GetAppTitle)
                    flemnu(1).enabled = False
                    btn(1).enabled = False
                End If
            End If
        End If
    Else
        cmbBatch.enabled = True
        txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM disbursement WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'CHQ' ORDER BY batch_no"
        Call LoadBox(cmbBatch, txtSQL, 0)
        txtSQL$ = "SELECT acc_id, acc_description + '(' + acc_currency + ')' FROM office_bank_accounts WHERE office_id = " & gOffID & " ORDER BY acc_description"
        Call LoadBox(cmbBankAcct, txtSQL, 0)
    End If
        
End Sub



Private Sub PrintCheques(ByVal inBatch As Integer, ByVal Source As Integer)
Dim frmTxt$, txtSQL$, Name$
Dim Leg As Integer
Dim legCount As Integer
Dim Cheque As Integer
Dim i As Integer
Dim maxCount As Integer
Dim saveSup As Long
Dim saveTrans As Long
Dim saveLeg As Long
Dim NetTotal As Currency
Dim printRpt2 As Boolean
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String

    frmTxt = ""
    Cheque = Val(txtChqNum.Text)
    
    txtSQL$ = "SELECT company_code, batch_no, supplier_customer, sup_cust_id, sum(net) as net FROM disbursement WHERE company_code = " & gCoID & " AND batch_no = " & inBatch & " GROUP BY company_code, batch_no, supplier_customer, sup_cust_id"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        gDB.BeginTrans
        Do Until RECSET(0).EOF
            If RECSET(0)("net") < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Batch processing stopped! Negative amount encountered for Transaction [No " & RECSET(0)("transaction_number") & "].", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            txtSQL$ = "UPDATE disbursement SET cheque_no = '" & Format(Cheque, "000000") & "', print_item_code = 'C' WHERE company_code = " & gCoID & " AND batch_no = " & inBatch & " AND supplier_customer = '" & RECSET(0)("supplier_customer") & "' AND sup_cust_id = " & RECSET(0)("sup_cust_id")
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            Cheque = Cheque + 1
            RECSET(0).MoveNext
        Loop
        gDB.CommitTrans
    End If

    frmTxt$ = "{disbursement.company_code} = " & gCoID & " AND {disbursement.batch_no} = " & inBatch & " AND {transaction_detail.leg_number} = 1.00 AND {disbursement.batch_type} = 'CHQ'"
    ReDim param(4)
    param(1) = Trim$(gOffID)
    txtSQL$ = "SELECT coychqbankbsb, coychqbankacctnum FROM EFT_Bank_Accounts WHERE coyofficeid = " & gOffID
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        param(2) = CStr(RECSET(0)("coychqbankacctnum"))
        param(3) = CStr(RECSET(0)("coychqbankbsb"))
    Else
        param(2) = "999999"
        param(3) = "999999"
    End If
    param(4) = CStr(Format(dtPick.Value, gDateFmt))
    ReDim sort(0)
    ReDim subfrmTxt(0)
    frmGrpTxt = ""
    rptTitle = "Disbursement Cheques"
    rptName = gRPTDIR & "chq1.rpt"
    'Note - Special micro character fonts must be installed on users computers
    Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
    flemnu(1).enabled = True
    btn(1).enabled = True
        
End Sub

Private Sub PostCheques(ByVal batch As Integer)
Dim txtSQL$, supcust$, jnrl$, ACCT$, acct1$, trns$
Dim trans_no() As Long
Dim exchange As Double
Dim i As Integer

    txtSQL$ = "SELECT disbursement.transaction_number, disbursement.leg_number, disbursement.company_code, disbursement.journal_code, disbursement.journal_type, disbursement.supplier_customer, disbursement.sup_cust_id, disbursement.name, disbursement.address_1, disbursement.address_2, disbursement.address_3, disbursement.address_4, disbursement.description, disbursement.cheque_no, disbursement.cheque_amt, disbursement.net, disbursement.currency_code, transaction_file.exchange FROM disbursement, transaction_file WHERE disbursement.transaction_number = transaction_file.transaction_number AND disbursement.company_code = " & gCoID & " AND disbursement.batch_no = " & batch & " ORDER BY disbursement.leg_number"
    If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
        i = 1
        Do Until RECSET(0).EOF
            ReDim Preserve trans_no(i)
            'pull transaction_number
            trans_no(i) = Val(GetId("TRANSACTION"))
            If trans_no(i) <= 0 Then
                Call MsgBox("Error Generating Transaction Numbers.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            i = i + 1
            RECSET(0).MoveNext
        Loop
        
        i = 1
        RECSET(0).MoveFirst
        gDB.BeginTrans
        Do Until RECSET(0).EOF
            txtSQL$ = "SELECT debit_credit, account_number FROM journal WHERE company_code = " & RECSET(0)("company_code") & " AND journal_code = '" & RECSET(0)("journal_code") & "'"
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                If RECSET(1)("debit_credit") = "D" Then
                    jnrl$ = "D"
                ElseIf RECSET(1)("debit_credit") = "C" Then
                    jnrl$ = "C"
                End If
                ACCT$ = Trim$(RECSET(1)("account_number"))
            End If
                
            If RECSET(0)("supplier_customer") = "C" Then
                supcust$ = "customer"
            Else
                supcust$ = "supplier"
            End If
                
            'txtSQL$ = "SELECT exchange, max(curr_start_date) FROM curr WHERE currency_type = 1 AND currency_code = '" & RECSET(0)("currency_code") & "' AND base_currency = '" & gCurr & "' GROUP BY exchange"
            'If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            '    exchange = Format(RECSET(1)("exchange"), "#0.00000000")
            'Else
            '    exchange = Format(1, "#0.00000000")
            'End If
            exchange = Format(RECSET(0)("exchange"), "#0.00000000")
            
            txtSQL$ = "INSERT INTO transaction_file (transaction_number, transaction_date, company_code, journal_code, journal_type, supplier_customer, " & supcust$ & ", name, address_1, address_2, address_3, address_4, status1, open_item, currency_code, exchange, cheque_MCO, gross, net, description, debit_credit, paid_amt, due_date, creator_id) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", '" & Format(Now, gDateFmt) & "', " & RECSET(0)("company_code") & ", '" & RECSET(0)("journal_code") & "', '" & RECSET(0)("journal_type") & "', '" & RECSET(0)("supplier_customer") & "', " & RECSET(0)("sup_cust_id") & ", '" & FixQuote(RECSET(0)("name")) & "', '" & Left$(FixQuote(RECSET(0)("address_1")), 49) & "', '" & Left$(FixQuote(RECSET(0)("address_2")), 49) & "', '" & Left$(FixQuote(RECSET(0)("address_3")), 49) & "', '" & Left$(FixQuote(RECSET(0)("address_4")), 49) & "', 1, 0, '" & RECSET(0)("currency_code") & "', " & exchange & ", '" & Trim$(FixQuote(RECSET(0)("cheque_no"))) & "', CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 'Batch# " & batch & " - Cheque Paid', '" & jnrl$ & "', 0, '', '" & FixQuote(gUSRID) & "')"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
                
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", 0, '" & jnrl$ & "', '" & ACCT$ & "', 'T', '', '" & FixQuote(RECSET(0)("description")) & "', CONVERT(money, '" & RECSET(0)("net") & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 1)"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
        
            If jnrl$ = "D" Then
                jnrl$ = "C"
            Else
                jnrl$ = "D"
            End If
                
            txtSQL$ = "SELECT account_number FROM transaction_file, journal WHERE transaction_file.journal_code = journal.journal_code and transaction_file.company_code = journal.company_code AND transaction_number = " & RECSET(0)("transaction_number")
            If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                acct1$ = Trim$(RECSET(1)("account_number"))
            End If
                
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, description, app_local, app_us, created_by) VALUES "
            txtSQL$ = txtSQL$ & "(" & trans_no(i) & ", 1, '" & jnrl$ & "', '" & acct1$ & "', 'T', '" & RECSET(0)("transaction_number") & "', CONVERT(varchar(50),'" & FixQuote(RECSET(0)("description")) & "'), CONVERT(money, '" & RECSET(0)("net") & "'), CONVERT(money, '" & Round(RECSET(0)("net") / exchange, 2) & "'), 2)"
            If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                Exit Sub
            End If
            
            If RECSET(0)("transaction_number") > 0 Then
                txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & RECSET(0)("transaction_number")
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    If RECSET(1)("net") = (RECSET(1)("paid_amt") + Round((RECSET(0)("net") / exchange), 2)) Then
                        txtSQL$ = "UPDATE transaction_file SET open_item = 0, paid_amt = paid_amt + " & Round((RECSET(0)("net") / exchange), 2) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
                    Else
                        txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & Round((RECSET(0)("net") / exchange), 2) & " WHERE transaction_number = " & RECSET(0)("transaction_number")
                    End If
                    If ATTEMPT(2, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
                        Exit Sub
                    End If
                End If
            End If
            
            i = i + 1
            RECSET(0).MoveNext
        Loop
        
        txtSQL$ = "DELETE FROM disbursement WHERE company_code = " & gCoID & " AND batch_no = " & batch
        If ATTEMPT(1, TRANSACTION, txtSQL$, False) < 0 Then
            gDB.RollbackTrans
            Call MsgBox("Error with this batch.", vbOKOnly, GetAppTitle)
            Exit Sub
        End If
        gDB.CommitTrans
    Else
        Call MsgBox("Transactions do not exist in this batch.", vbOKOnly, GetAppTitle)
        Exit Sub
    End If

    gCHANGE = True
    Call MsgBox("Your Transaction(s) has been Successfully Posted.", vbOKOnly, GetAppTitle)
    
End Sub

Private Sub txtChqNum_GotFocus()
    'select text on focus
    txtChqNum.SelStart = 0
    txtChqNum.SelLength = Len(txtChqNum)
End Sub
