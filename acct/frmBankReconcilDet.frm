VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmBankReconcilDet 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Bank Reconciliation"
   ClientHeight    =   6225
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   9030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSearch 
      Caption         =   "&Find Transactions"
      Height          =   255
      Left            =   7200
      TabIndex        =   11
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   6840
      TabIndex        =   7
      Top             =   480
      Width           =   2040
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   2895
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Caption         =   "Payments Summary"
      Height          =   855
      Left            =   6240
      TabIndex        =   35
      Top             =   2160
      Width           =   2775
      Begin VB.Label lbl 
         Caption         =   "Total Payments"
         Height          =   255
         Index           =   18
         Left            =   120
         TabIndex        =   39
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Payments Cleared"
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   38
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label lblBalance 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Index           =   2
         Left            =   1440
         TabIndex        =   37
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblBalance 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Index           =   3
         Left            =   1440
         TabIndex        =   36
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   9030
      TabIndex        =   31
      Top             =   5610
      Width           =   9030
      Begin VB.CommandButton btnMain 
         Caption         =   "Clear &All"
         Height          =   375
         Index           =   0
         Left            =   4800
         TabIndex        =   13
         Top             =   120
         Width           =   975
      End
      Begin VB.CommandButton btnMain 
         Caption         =   "&Close"
         Height          =   375
         Index           =   3
         Left            =   8040
         TabIndex        =   16
         Top             =   120
         Width           =   975
      End
      Begin VB.CommandButton btnMain 
         Caption         =   "&Done"
         Height          =   375
         Index           =   2
         Left            =   6960
         TabIndex        =   15
         Top             =   120
         Width           =   975
      End
      Begin VB.CommandButton btnMain 
         Caption         =   "&Postpone"
         Height          =   375
         Index           =   1
         Left            =   5880
         TabIndex        =   14
         Top             =   120
         Width           =   975
      End
      Begin VB.Label lblW 
         Caption         =   "Please click  the 'C' column to clear transactions from your statement or push 'Clear All' button to clear all transactions."
         ForeColor       =   &H80000002&
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   32
         Top             =   120
         Width           =   4575
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Balance"
      Height          =   2055
      Left            =   6240
      TabIndex        =   22
      Top             =   3360
      Width           =   2775
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   4
         Left            =   1320
         TabIndex        =   43
         Text            =   "0"
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   1320
         TabIndex        =   42
         Text            =   "0"
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   3
         Left            =   1320
         TabIndex        =   41
         Text            =   "0"
         Top             =   960
         Width           =   1335
      End
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   2
         Left            =   1320
         TabIndex        =   40
         Text            =   "0"
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "GL Bal:"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   34
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label lblBalance 
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   1200
         TabIndex        =   33
         Top             =   1320
         Width           =   135
      End
      Begin VB.Label lblBalance 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   24
         Left            =   1200
         TabIndex        =   30
         Top             =   240
         Width           =   135
      End
      Begin VB.Label lbl 
         Caption         =   "Statement"
         Height          =   375
         Index           =   23
         Left            =   120
         TabIndex        =   29
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lblBalance 
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   21
         Left            =   1200
         TabIndex        =   28
         Top             =   960
         Width           =   135
      End
      Begin VB.Label lblBalance 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   20
         Left            =   1200
         TabIndex        =   27
         Top             =   600
         Width           =   135
      End
      Begin VB.Label lblBalance 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   4
         Left            =   1320
         TabIndex        =   26
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Difference"
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   25
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Cheques Outstanding"
         Height          =   375
         Index           =   9
         Left            =   120
         TabIndex        =   24
         Top             =   960
         Width           =   975
      End
      Begin VB.Label lbl 
         Caption         =   "Deposits in Transit"
         Height          =   375
         Index           =   8
         Left            =   120
         TabIndex        =   23
         Top             =   600
         Width           =   975
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdDetail 
      Height          =   4215
      Left            =   120
      TabIndex        =   12
      Top             =   1320
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   7435
      _Version        =   393216
      Cols            =   3
      AllowUserResizing=   3
   End
   Begin VB.Frame Frm2 
      Caption         =   "Deposits Summary"
      Height          =   855
      Left            =   6240
      TabIndex        =   17
      Top             =   1200
      Width           =   2775
      Begin VB.Label lblBalance 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Index           =   1
         Left            =   1440
         TabIndex        =   21
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label lblBalance 
         Alignment       =   1  'Right Justify
         Caption         =   "0"
         Height          =   255
         Index           =   0
         Left            =   1440
         TabIndex        =   19
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lbl 
         Caption         =   "Deposits Cleared"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   20
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Total Deposits"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   1335
      End
   End
   Begin MSComCtl2.DTPicker dtItem 
      Height          =   315
      Left            =   6840
      TabIndex        =   5
      Top             =   120
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "MMM dd yyyy"
      Format          =   66125827
      CurrentDate     =   36851
   End
   Begin VB.OptionButton Opt 
      Caption         =   "by Transaction Date"
      Height          =   255
      Index           =   1
      Left            =   4200
      TabIndex        =   10
      Top             =   840
      Width           =   1815
   End
   Begin VB.OptionButton Opt 
      Caption         =   "by Deposit / Check Number"
      Height          =   255
      Index           =   0
      Left            =   1800
      TabIndex        =   9
      Top             =   840
      Value           =   -1  'True
      Width           =   2415
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Ending Statement Balance:"
      Height          =   255
      Index           =   5
      Left            =   4800
      TabIndex        =   6
      Top             =   480
      Width           =   1935
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Sort Transactions"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Statement &Date:"
      Height          =   255
      Index           =   21
      Left            =   5520
      TabIndex        =   4
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Account to Reconcile:"
      Height          =   255
      Index           =   3
      Left            =   0
      TabIndex        =   2
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Compa&ny:"
      Height          =   255
      Index           =   4
      Left            =   720
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "frmBankReconcilDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Loading As Integer

Private Sub btnMain_click(Index As Integer)
Dim txtSQL$
Dim i As Integer
Dim tmpdate As Date
Dim frmTxt As String
Dim frmGrpTxt$
Dim sort() As String
Dim rptName As String
Dim rptTitle As String
Dim param() As String
Dim subfrmTxt() As String

    Select Case Index
    Case 0:     'Clear All
        For i = 1 To grdDetail.Rows - 1
            grdDetail.TextMatrix(i, 3) = ""
        Next i
        Call calcTotal
        Exit Sub
        
    Case 1:     'PostPone
        gDB.BeginTrans
        For i = 1 To grdDetail.Rows - 1
            If grdDetail.RowData(i) > 0 Then
                txtSQL$ = "UPDATE transaction_file SET rec_status = '" & Trim$(grdDetail.TextMatrix(i, 3)) & "' "
                txtSQL$ = txtSQL$ & "WHERE transaction_number = '" & grdDetail.RowData(i) & "' "
            Else
                txtSQL$ = "UPDATE transaction_file SET rec_status = '" & Trim$(grdDetail.TextMatrix(i, 3)) & "' "
                txtSQL$ = txtSQL$ & "WHERE transaction_date >= '" & Trim$(grdDetail.TextMatrix(i, 1)) & "' "
                txtSQL$ = txtSQL$ & "AND transaction_date < '" & Format(DateAdd("d", 1, Trim$(grdDetail.TextMatrix(i, 1))), gDateFmt) & "' "
                txtSQL$ = txtSQL$ & "AND journal_code = '" & Trim$(grdDetail.TextMatrix(i, 6)) & "' "
                txtSQL$ = txtSQL$ & "AND journal_type = '" & Trim$(grdDetail.TextMatrix(i, 7)) & "' "
            End If
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        Next i
        gDB.CommitTrans
        
    Case 2:     'Done
        'reconciliation
        gDB.BeginTrans
        For i = 1 To grdDetail.Rows - 1
            If grdDetail.TextMatrix(i, 3) = "C" Then
                If grdDetail.RowData(i) > 0 Then
                    txtSQL$ = "UPDATE transaction_file SET rec_status = 'R' "
                    txtSQL$ = txtSQL$ & "WHERE transaction_number = " & grdDetail.RowData(i) & " "
                Else
                    txtSQL$ = "UPDATE transaction_file SET rec_status = 'R' "
                    txtSQL$ = txtSQL$ & "WHERE transaction_date > = '" & Trim$(grdDetail.TextMatrix(i, 1)) & "' "
                    txtSQL$ = txtSQL$ & "AND transaction_date < '" & Format(DateAdd("d", 1, Trim$(grdDetail.TextMatrix(i, 1))), gDateFmt) & "' "
                    txtSQL$ = txtSQL$ & "AND journal_code = '" & Trim$(grdDetail.TextMatrix(i, 6)) & "' "
                    txtSQL$ = txtSQL$ & "AND journal_type = '" & Trim$(grdDetail.TextMatrix(i, 7)) & "' "
                End If
                If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                     gDB.RollbackTrans
                     Exit Sub
                End If
            End If
        Next i
        gDB.CommitTrans
        
        Call MsgBox("Account " & cmbAcct.Text & " has been successfully Reconciled.", vbOKOnly, GetAppTitle)
        
        btnMain(1).enabled = False
        btnMain(2).enabled = False

        If MsgBox("Do you want to print a Bank Reconciliation Report?", vbYesNo, "Bank Reconciliation Report") = vbYes Then
            tmpdate = DateAdd("d", 1, dtItem.Value)
            frmTxt = "{company.company_code} = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND {gl.account_number} = '" & Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1)) & "' AND {transaction_rec_view.transaction_date} < Date(" & Year(tmpdate) & "," & Month(tmpdate) & "," & day(tmpdate) & ")"
            ReDim param(5)
            param(1) = Trim$(txtItem(4).Text)
            param(2) = Trim$(txtItem(1).Text)
            param(3) = Trim$(lblBalance(1).Caption)
            param(4) = Trim$(lblBalance(3).Caption)
            param(5) = "Date(" & Year(dtItem.Value) & "," & Month(dtItem.Value) & "," & day(dtItem.Value) & ")"
            ReDim sort(0)
            ReDim subfrmTxt(0)
            frmGrpTxt = ""
            rptTitle = "Reconciliation"
            rptName = gRPTDIR & "Bank_Rec.rpt"

            Call ViewReport(rptTitle, rptName, frmTxt, param(), sort(), frmGrpTxt, subfrmTxt())
            Exit Sub
        End If
        
    Case 3:     'Close
        
    End Select
    Unload Me
        
End Sub

Private Sub btnSearch_Click()
Dim txtSQL$
Dim ACCT As String
Dim tmpdate As String
Dim i As Integer
Dim rcds&

    If Not IsNumeric(txtItem(0).Text) Then
        MsgBox "Please Enter a Statement Ending Balance.", vbOKOnly, GetAppTitle
        Exit Sub
    Else
        txtItem(0).Text = Format(txtItem(0).Text, "###0.00;-###0.00")
        txtItem(4).Text = Format(txtItem(0).Text, "###0.00;-###0.00")
    End If
        
    ACCT = Trim$(Left$(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1))

    'Pull Gl Balance
    txtSQL$ = "SELECT beg_bal FROM balance "
    txtSQL$ = txtSQL$ & "WHERE month = " & Month(dtItem.Value) & " AND balance_type = 'A' "
    txtSQL$ = txtSQL$ & "AND account_number = '" & ACCT & "' "
    txtSQL$ = txtSQL$ & "AND company_code = " & cmbComp.ItemData(cmbComp.ListIndex)
    txtSQL$ = txtSQL$ & " AND fiscal_year = '" & Year(dtItem.Value) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtItem(1).Text = Format(RECSET(0)("beg_bal"), "###0.00;-###0.00")
        'Add total deposits
        tmpdate = "1 " & MonthName(Month(dtItem.Value), True) & " " & Year(dtItem.Value)
        txtSQL$ = "SELECT SUM(convert(money,debit_sum)), SUM(CONVERT(money,credit_sum)), trans_type "
        txtSQL$ = txtSQL$ & "FROM transaction_rec_view WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND rec_status <> 'R' "
        txtSQL$ = txtSQL$ & "AND account_number = '" & ACCT & "' AND transaction_date >= '" & tmpdate & "' AND transaction_date < '" & Format(DateAdd("d", 1, dtItem.Value), "dd mmm yyyy") & "' GROUP BY trans_type" 'tp fix for date
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            Do Until RECSET(0).EOF
                If RECSET(0)("trans_type") = "D" And Not vb6IsNull(RECSET(0).Fields(0).Value) Then
                    txtItem(1).Text = Format(Val(txtItem(1).Text) + RECSET(0).Fields(0).Value, "###0.00;-###0.00")
                Else
                    txtItem(1).Text = Format(Val(txtItem(1).Text) - RECSET(0).Fields(1).Value, "###0.00;-###0.00")
                End If
                RECSET(0).MoveNext
            Loop
        End If
    End If
    
    Call CLEARGrid(grdDetail, "Date" & vbTab & "Deposit/Check" & vbTab & "C" & vbTab & "Deposits" & vbTab & "Payments" & vbTab & "Jrnl" & vbTab & "Type")
    grdDetail.Rows = grdDetail.FixedRows + 1
    'grdDetail
    txtSQL$ = "SELECT DISTINCT transaction_number, transaction_date, check_MCO, rec_status, debit_sum, credit_sum, journal_code, journal_type, trans_type " 'iv add distinct
    txtSQL$ = txtSQL$ & "FROM transaction_rec_view WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND rec_status <> 'R' "
    txtSQL$ = txtSQL$ & "AND account_number = '" & ACCT & "'"
    txtSQL$ = txtSQL$ & " AND transaction_date < '" & Format(DateAdd("d", 1, dtItem.Value), "dd mmm yyyy") & "'"  'tp fix for date
    If opt(0).Value = True Then
        txtSQL$ = txtSQL$ & " ORDER BY trans_type, check_MCO, transaction_date"
    Else
        txtSQL$ = txtSQL$ & " ORDER BY transaction_date, trans_type, check_MCO"
    End If
    
    rcds& = ATTEMPT(0, QUERY, txtSQL$, True)
    i = 0
    If rcds& > 0 Then
        grdDetail.Rows = grdDetail.FixedRows + rcds&
        Do Until RECSET(0).EOF
            i = i + 1
            grdDetail.RowData(i) = RECSET(0)("transaction_number")
            grdDetail.TextMatrix(i, 1) = Format(RECSET(0)("transaction_date"), gDateFmt)
            grdDetail.TextMatrix(i, 2) = Format(RECSET(0)("check_MCO"))
            grdDetail.TextMatrix(i, 3) = Format(RECSET(0)("rec_status"))
            If Format(RECSET(0)("trans_type")) = "D" Then
                grdDetail.TextMatrix(i, 4) = Format(RECSET(0)("debit_sum"), "###0.00;-###0.00")
            Else
                grdDetail.TextMatrix(i, 5) = Format(RECSET(0)("credit_sum"), "###0.00;-###0.00")
            End If
            grdDetail.TextMatrix(i, 6) = Format(RECSET(0)("journal_code"))
            grdDetail.TextMatrix(i, 7) = Format(RECSET(0)("journal_type"))
            
            RECSET(0).MoveNext
        Loop
    End If
    
    Call calcTotal
    
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$

    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT DISTINCT 0, account_number + ' - ' + description FROM gl"
        txtSQL$ = txtSQL$ & " WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND active = 1"
        txtSQL$ = txtSQL$ & " AND LEN(rtrim(bank_account_no)) > 0"
        txtSQL$ = txtSQL$ & " AND bank_account_no NOT IN ('None', 'Not for use')"
        Call LoadBox(cmbAcct, txtSQL$, 0)
    End If
    
End Sub

Private Sub Form_Load()
Dim txtSQL$
    
    Loading = True
    
    Call PlaceForm(Me)
    
    grdDetail.Cols = 8
    grdDetail.ColWidth(0) = 0
    grdDetail.ColWidth(1) = 1200
    grdDetail.TextMatrix(0, 1) = "Date"
    grdDetail.ColWidth(2) = 1800
    grdDetail.TextMatrix(0, 2) = "Deposit/Check"
    grdDetail.ColAlignment(2) = flexAlignLeftCenter
    grdDetail.ColWidth(3) = 200
    grdDetail.TextMatrix(0, 3) = "C"
    grdDetail.ColWidth(4) = 1200
    grdDetail.TextMatrix(0, 4) = "Deposits"
    grdDetail.ColAlignment(4) = flexAlignRightCenter
    grdDetail.ColWidth(5) = 1200
    grdDetail.TextMatrix(0, 5) = "Payments"
    grdDetail.ColAlignment(5) = flexAlignRightCenter
    grdDetail.TextMatrix(0, 6) = "Jrnl"
    grdDetail.ColWidth(6) = 500
    grdDetail.TextMatrix(0, 7) = "Type"
    grdDetail.ColWidth(7) = 500
    
    dtItem.Value = Now
    
    'Load cmbComp
    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    
    Loading = False
    
End Sub


Private Sub grdDetail_Click()
Dim i As Integer

    If grdDetail.col = 3 Then
        For i = grdDetail.Row To grdDetail.rowsel
            If grdDetail.TextMatrix(grdDetail.Row, 3) = "C" Then
                grdDetail.TextMatrix(grdDetail.Row, 3) = ""
            Else
                grdDetail.TextMatrix(grdDetail.Row, 3) = "C"
            End If
        Next i
    End If
    Call calcTotal
      
End Sub


Private Sub calcTotal()
Dim i As Integer
Dim D1 As Currency
Dim D2 As Currency
Dim c1 As Currency
Dim C2 As Currency

    D1 = 0
    D2 = 0
    c1 = 0
    C2 = 0
    For i = 1 To grdDetail.Rows - 1
        If Len(Trim$(grdDetail.TextMatrix(i, 4))) > 0 Then     'sum Deposit
            D1 = D1 + Val(grdDetail.TextMatrix(i, 4))
            If Trim$(grdDetail.TextMatrix(i, 3)) = "C" Then
                D2 = D2 + Val(grdDetail.TextMatrix(i, 4))
            End If
        End If
        If Len(Trim$(grdDetail.TextMatrix(i, 5))) > 0 Then     'sum Payment
            c1 = c1 + Val(grdDetail.TextMatrix(i, 5))
            If Trim$(grdDetail.TextMatrix(i, 3)) = "C" Then
                C2 = C2 + Val(grdDetail.TextMatrix(i, 5))
            End If
        End If
    Next i
    
    lblBalance(0).Caption = Format(D1, "###0.00;-###0.00")
    lblBalance(1).Caption = Format(D2, "###0.00;-###0.00")
    txtItem(2).Text = Format(D1 - D2, "###0.00;-###0.00")
    
    lblBalance(2).Caption = Format(c1, "###0.00;-###0.00")
    lblBalance(3).Caption = Format(C2, "###0.00;-###0.00")
    txtItem(3).Text = Format(c1 - C2, "###0.00;-###0.00")
    
    lblBalance(4).Caption = Format(Val(txtItem(4).Text) + Val(txtItem(2).Text) - Val(txtItem(3).Text) - Val(txtItem(1).Text), "###0.00;-###0.00")
    If Val(lblBalance(4).Caption) = 0 Then
        btnMain(2).enabled = True
    Else
        btnMain(2).enabled = False
    End If
    
End Sub

Private Sub grdDetail_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 67 And Shift = 2 Then
        Clipboard.clear
        Clipboard.SetText grdDetail.clip
    ElseIf grdDetail.col = 3 Then
        If KeyCode = vbKeyReturn Then
            If grdDetail.TextMatrix(grdDetail.Row, 3) = "C" Then
                    grdDetail.TextMatrix(grdDetail.Row, 3) = ""
            Else
               grdDetail.TextMatrix(grdDetail.Row, 3) = "C"
            End If
        End If
    End If
    Call calcTotal
End Sub
