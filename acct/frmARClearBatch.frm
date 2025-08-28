VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmARClearBatch 
   Caption         =   "Post/Clear Bookings From Debtors"
   ClientHeight    =   8040
   ClientLeft      =   2145
   ClientTop       =   1680
   ClientWidth     =   10605
   LinkTopic       =   "Form1"
   ScaleHeight     =   8040
   ScaleWidth      =   10605
   Begin VB.Frame Frame2 
      Height          =   7935
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   10575
      Begin VB.TextBox txtItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   7
         Left            =   1800
         TabIndex        =   4
         Top             =   6240
         Width           =   1785
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   0
         Left            =   5160
         TabIndex        =   5
         Top             =   6240
         Width           =   1425
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   5760
         TabIndex        =   8
         Tag             =   "account_number"
         Text            =   "cmbAcct"
         Top             =   6960
         Width           =   3375
      End
      Begin VB.CommandButton btn 
         Caption         =   "&Close"
         Height          =   375
         Index           =   0
         Left            =   9240
         TabIndex        =   10
         Top             =   7320
         Width           =   1215
      End
      Begin VB.ComboBox cmbJour 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   6960
         Width           =   3495
      End
      Begin VB.ComboBox cmbJType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   7320
         Width           =   3495
      End
      Begin VB.CheckBox chk 
         Caption         =   "Select &All"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   5760
         Width           =   1095
      End
      Begin VB.CommandButton btn 
         Caption         =   "&Post/Clear From Debtors"
         Height          =   495
         Index           =   1
         Left            =   9240
         TabIndex        =   9
         Top             =   6720
         Width           =   1215
      End
      Begin VB.ComboBox cmbBatch 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   720
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Tag             =   "city_id"
         Top             =   240
         Width           =   4815
      End
      Begin VB.TextBox txt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   7080
         MaxLength       =   16
         TabIndex        =   2
         Top             =   1080
         Visible         =   0   'False
         Width           =   1065
      End
      Begin MSFlexGridLib.MSFlexGrid grd 
         Height          =   4815
         Left            =   120
         TabIndex        =   1
         Top             =   840
         Width           =   10335
         _ExtentX        =   18230
         _ExtentY        =   8493
         _Version        =   393216
         Cols            =   7
         AllowUserResizing=   1
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   8
         Left            =   6840
         TabIndex        =   25
         Top             =   6240
         Width           =   1815
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "0.00"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   6
         Left            =   8880
         TabIndex        =   24
         Top             =   5760
         Width           =   1215
      End
      Begin VB.Label lbl 
         Caption         =   "&Batch Value To Be Cleared:"
         Height          =   255
         Index           =   5
         Left            =   6720
         TabIndex        =   23
         Top             =   5760
         Width           =   2055
      End
      Begin VB.Line Line1 
         Index           =   0
         X1              =   120
         X2              =   10320
         Y1              =   6600
         Y2              =   6600
      End
      Begin VB.Label lbl 
         Caption         =   "&Total Cheque(s) Value:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   22
         Top             =   6240
         Width           =   1695
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Credit"
         ForeColor       =   &H000000C0&
         Height          =   195
         Index           =   11
         Left            =   6720
         TabIndex        =   21
         Top             =   6720
         Width           =   405
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Debit"
         ForeColor       =   &H000000C0&
         Height          =   195
         Index           =   10
         Left            =   2280
         TabIndex        =   20
         Top             =   6720
         Width           =   375
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Account:"
         Height          =   255
         Index           =   9
         Left            =   4920
         TabIndex        =   19
         Top             =   6960
         Width           =   735
      End
      Begin VB.Label lblW 
         Caption         =   "Please click the 'X' column to process specific bookings."
         ForeColor       =   &H80000002&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   600
         Width           =   4215
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "&Journal:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   600
         TabIndex        =   17
         Top             =   6960
         Width           =   615
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Journal &Type:"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   16
         Top             =   7320
         Width           =   1095
      End
      Begin VB.Label lbl 
         Caption         =   "&Batch:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   15
         Top             =   240
         Width           =   615
      End
      Begin VB.Label lblCur 
         Caption         =   "Base Currency"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   0
         Left            =   8760
         TabIndex        =   14
         Top             =   6240
         Width           =   1335
      End
      Begin VB.Label lbl 
         Caption         =   "Account Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1455
         TabIndex        =   13
         Top             =   7680
         Width           =   2640
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Exchange Rate:"
         Height          =   255
         Index           =   1
         Left            =   3720
         TabIndex        =   12
         Top             =   6240
         Width           =   1335
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00E0E0E0&
         Index           =   1
         X1              =   120
         X2              =   10320
         Y1              =   6600
         Y2              =   6600
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   0
      End
   End
End
Attribute VB_Name = "frmARClearBatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim fCompanyCode As Integer
' Kevin Thomas - 24/11/2011
' Used to save the original height and width of a form before it is resized
' via the maximize button, used in the ResizeMe nad InitForm routines
Public lFormHeight             As Long
Public lFormWidth              As Long
Private Sub PostReceivables()

Dim transNumber() As Long
Dim curType As String
Dim Description As String
Dim address_1 As String
Dim address_2 As String
Dim address_3 As String
Dim address_4 As String
Dim debit_credit As String
Dim AccNo As String
Dim foreign_amt As String
Dim base_amt As String
Dim jType As String
Dim i As Integer
Dim txtSQL$

    'Validate Total Cheque Amount
    If Not IsNumeric(txtItem(7).Text) Then
        MsgBox "Please enter a valid total cheque amount.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
        
    'Validate Exchange
    If Not IsNumeric(txtItem(0).Text) Or Val(txtItem(0).Text) <= 0 Then
        MsgBox "Please enter a valid exchange rate.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    'Validate Total Debits = Total Credits
    If Val(txtItem(7).Text) <> Val(lbl(6).Caption) Then
        MsgBox "Total of Debits DO NOT EQUAL total of Credits.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
        
    'Validate Journal
    If cmbJour.ListIndex < 0 Then
        MsgBox "A Journal must be selected.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    'Validate Journal Type
    If cmbJType.ListIndex < 0 Then
        MsgBox "A Journal must be selected.", vbOKOnly, GetAppTitle
        Exit Sub
    End If
    
    'Validate Account
    If cmbAcct.ListIndex < 0 Then
        MsgBox "An Account must be selected.", vbOKOnly, GetAppTitle
        Exit Sub
    End If

    'Save journal type
    If cmbJType.ListIndex < 0 Then
        jType = ""
    Else
        jType = Trim(Left(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
    End If
    
    If MsgBox("Are you sure you want to POST/CLEAR the selected Reservations from Debtors", vbYesNo, GetAppTitle) = vbNo Then Exit Sub
    
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then
            'Get next available transaction number
            ReDim Preserve transNumber(i)
            transNumber(i) = GetId("TRANSACTION")
            If transNumber(i) <= 0 Then
                Me.Tag = 0
                MsgBox "Error Generating Transaction Numbers.  Please Try Again.", vbExclamation, GetAppTitle
                Exit Sub
            End If
        End If
    Next i
    
    'Post/Clear the selected reservations to the debtors accounts
    gDB.BeginTrans
    For i = 1 To grd.Rows - 1
        If grd.TextMatrix(i, 1) = "x" And grd.TextMatrix(i, 2) <> "" Then

            'Retrieve address details of customer
            txtSQL$ = "SELECT post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as post_address_4, third_party_id FROM customer_view WHERE customer_id = " & grd.TextMatrix(i, 9)
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                'Use address of third party(bill to address)
                If RECSET(0)("third_party_id") > 0 Then
                    txtSQL$ = "SELECT post_address_1, post_address_2, post_address_3, post_city + ', ' + post_state + ' ' + post_zip + ' '+ post_country as post_address_4 FROM customer_view WHERE customer_id = " & RECSET(0)("third_party_id")
                    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                        address_1 = RECSET(0)("post_address_1")
                        address_2 = RECSET(0)("post_address_2")
                        address_3 = RECSET(0)("post_address_3")
                        address_4 = RECSET(0)("post_address_4")
                    End If
                Else    'location address
                    address_1 = RECSET(0)("post_address_1")
                    address_2 = RECSET(0)("post_address_2")
                    address_3 = RECSET(0)("post_address_3")
                    address_4 = RECSET(0)("post_address_4")
                End If
            End If

            'Set Description
            Description = "Batch # " & Trim(Left(cmbBatch.Text, InStr(cmbBatch.Text, "-") - 1)) & "(" & Format(Now, "short date") & ")" & Trim(grd.TextMatrix(i, 7))
            
            'Retrieve Account Details
            txtSQL$ = "SELECT debit_credit, account_number FROM journal WHERE company_code = " & fCompanyCode & " AND journal_code = '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "'"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If RECSET(0).fields(0).Value = "D" Then
                    debit_credit = "D"
                ElseIf RECSET(0).fields(0).Value = "C" Then
                    debit_credit = "C"
                End If
                AccNo = Trim(RECSET(0)("account_number"))
            End If

            'Store the amount of the reservation in its selling currency
            foreign_amt = Format(grd.TextMatrix(i, 6), "###0.00;-###0.00")
            'Calculate and store the amount of the reservation in the default currency of the company
            base_amt = Format(grd.TextMatrix(i, 6) / Trim(txtItem(0).Text), "###0.00;-###0.00")

            'Insert record into Transaction File
            txtSQL$ = "INSERT INTO transaction_file (transaction_number,transaction_date, company_code, journal_code, journal_type, supplier_customer, customer, name, currency_code, exchange, check_mco, gross, net, debit_credit, open_item, status1, address_1, address_2, address_3, address_4, due_date, creator_id, description, paid_amt) VALUES"
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", '" & Now & "', " & fCompanyCode & ", '" & Left(cmbJour.Text, InStr(cmbJour.Text, "-") - 1) & "', '" & jType & "', 'C', " & grd.TextMatrix(i, 9) & ", '" & FixQuote(grd.TextMatrix(i, 8)) & "', '" & grd.TextMatrix(i, 5) & "', " & Trim(txtItem(0).Text) & ", '" & FixQuote(grd.TextMatrix(i, 7)) & "', " & base_amt & ", " & base_amt & ", '" & debit_credit & "', 0, 1, '" & Left(FixQuote(Trim(address_1)), 49) & "', '" & Left(FixQuote(Trim(address_2)), 49) & "', '" & Left(FixQuote(Trim(address_3)), 49) & "', '" & Left(FixQuote(Trim(address_4)), 49) & "', '', '" & FixQuote(gUSRID) & "', '" & Left(FixQuote(Trim(Description)), 49) & "',0)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If

            'Insert leg 0 record into transaction_detail file
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, app_local, app_us, created_by, description) VALUES "
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", 0, '" & debit_credit & "', '" & AccNo & "', 'T', '', " & foreign_amt & ", " & base_amt & ", 2, '" & Trim(FixQuote(Description)) & "')"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
            
            'Insert Leg 1 into transaction_detail file
            txtSQL$ = "INSERT INTO transaction_detail (transaction_number, leg_number, debit_credit, account_number, apply_to, ref_number, transaction_type, description, app_local, app_us, created_by) VALUES"
            txtSQL$ = txtSQL$ & "(" & transNumber(i) & ", 1, 'C', '" & Left(cmbAcct.Text, InStr(cmbAcct.Text, "-") - 1) & "', 'T', " & grd.TextMatrix(i, 3) & ", '', '" & Trim(FixQuote(Description)) & "', " & foreign_amt & ", " & base_amt & ", 1)"
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                    gDB.RollbackTrans
                    Exit Sub
            End If
            
            'Update paid amount on transaction_file
            txtSQL$ = "SELECT net, paid_amt FROM transaction_file WHERE transaction_number = " & grd.TextMatrix(i, 3)
            If ATTEMPT(0, QUERY, txtSQL$, False) > 0 Then
                If RECSET(0)("net") = RECSET(0)("paid_amt") + Val(base_amt) Then
                    txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & Val(base_amt) & ", open_item = 0 WHERE transaction_number = " & grd.TextMatrix(i, 3)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Me.Tag = 0
                        Exit Sub
                    End If
                Else
                    txtSQL$ = "UPDATE transaction_file SET paid_amt = paid_amt + " & Val(base_amt) & " WHERE transaction_number = " & grd.TextMatrix(i, 3)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If
            
            'Delete record from receivable file
            txtSQL$ = "DELETE FROM receivable WHERE trip_id = " & grd.TextMatrix(i, 2) & " AND transaction_number = " & grd.TextMatrix(i, 3) & " AND batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                gDB.RollbackTrans
                Exit Sub
            End If
        End If
    Next i
    gDB.CommitTrans
    MsgBox "Selected Reservations have been Posted/Cleared from Debtors.", vbOKOnly, GetAppTitle

    'Reload grid with reservations from the receivable file
    txtSQL$ = "SELECT trip_id, '', trip_id as trip, transaction_number, amt, currency_code, case when paid_amt > 0 then paid_amt else amt end, '', name, customer_id FROM receivable WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " ORDER BY trip_id"
    Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Trans#" & vbTab & "Recv. Amnt" & vbTab & "Currency" & vbTab & "Amt to Apply" & vbTab & "Cheque#" & vbTab & "Customer Name" & vbTab & "Cust#")
    Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Trans#" & vbTab & "Recv. Amnt" & vbTab & "Currency" & vbTab & "Amt to Apply" & vbTab & "Cheque#" & vbTab & "Customer Name" & vbTab & "Cust#")
    txt.Text = ""
    'Clear Tag
    txt.Tag = ""
    txt.Visible = False
    chk.Value = vbUnchecked
    txtItem(7).Text = ""
    lbl(8).Caption = "0.00"
    lbl(6).Caption = "0.00"
End Sub
Private Sub btn_Click(Index As Integer)
    'if editing textbox already on grid, transfer contents into original cell
    If txt.Tag <> "" Then
        FillCell txt.Tag, txt.Text
    End If
    flemnu_Click (Index)
End Sub

Private Sub chk_Click()
    Dim i As Integer
    'Select/Deselect rows
    If chk.Value = 1 Then
        For i = 1 To grd.Rows - 1
            grd.TextArray(i * grd.Cols + 1) = "x"
        Next i
    Else
        For i = 1 To grd.Rows - 1
                 grd.TextArray(i * grd.Cols + 1) = ""
        Next i
    End If
    Call calCredit
End Sub
Private Sub calCredit()

'Recalculate the total of the credits, only for rows that have been selected
Dim total As Double
Dim i As Integer
        total = 0#
        For i = 1 To grd.Rows - 1
            If grd.TextArray(i * grd.Cols + 1) = "x" Then
                total = total + Val(grd.TextMatrix(i, 6))
            End If
        Next i
        lbl(6).Caption = Format(total, "#0.00")

End Sub

Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
    
    i = Trim(cmbAcct.Text)
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM gl WHERE company_code = " & gCoID & " AND account_number LIKE '" & FixQuote(i) & "%' AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    
End Sub

Private Sub cmbAcct_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmbAcct_LostFocus
    End If
End Sub

Private Sub cmbAcct_LostFocus()
    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        Call ChooseText_wDash(cmbAcct, Trim(cmbAcct.Text))
        cmbAcct.SetFocus
    End If
End Sub

Private Sub cmbJour_Click()
Dim txtSQL$

    'Load Journal type
    cmbJType.clear
    If cmbJour.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & gCoID & " AND journal_code = '" & Left(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
    End If
    
    txtSQL$ = "SELECT journal.account_number + '-' + gl.description, journal.debit_credit, open_sw FROM journal, gl WHERE (journal.company_code = gl.company_code AND journal.account_number = gl.account_number) AND journal.company_code = " & gCoID & " AND journal_code = '" & Left(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
    If ATTEMPT(3, QUERY, txtSQL$, True) > 0 Then
        lbl(0).Caption = RECSET(3).fields(0).Value
    End If
        
    If Loading Then Exit Sub

End Sub

Private Sub cmbBatch_Click()
Dim txtSQL$
    
    If cmbBatch.ListIndex > -1 Then
        chk.Value = False
        lbl(6).Caption = "0.00"
        lbl(8).Caption = "0.00"
        
        'Load Grid with reservations from the receivable file
        txtSQL$ = "SELECT trip_id, '', trip_id as trip, transaction_number, amt, currency_code, case when paid_amt > 0 then paid_amt else amt end, '', name, customer_id FROM dbo.receivable WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex) & " ORDER BY trip_id"
        Call CLEARGrid(grd, "x" & vbTab & "Res#" & vbTab & "Trans#" & vbTab & "Recv. Amnt" & vbTab & "Currency" & vbTab & "Amt to Apply" & vbTab & "Cheque#" & vbTab & "Customer Name" & vbTab & "Cust#")
        Call LoadGrid(grd, txtSQL, "x" & vbTab & "Res#" & vbTab & "Trans#" & vbTab & "Recv. Amnt" & vbTab & "Currency" & vbTab & "Amt to Apply" & vbTab & "Cheque#" & vbTab & "Customer Name" & vbTab & "Cust#")

        'Load Journal combo box and Default Exchange Rate
        txtSQL$ = "SELECT DISTINCT company_code, currency_code FROM receivable WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
        If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
            fCompanyCode = RECSET(1)("company_code")
                        
            'Retrieve currency of batch file
            txtSQL$ = "SELECT DISTINCT currency_code FROM receivable WHERE batch_no = " & cmbBatch.ItemData(cmbBatch.ListIndex)
            If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                        
                'Set default exchange rate
                txtSQL$ = "SELECT exchange FROM curr WHERE currency_type = 2 AND currency_code = '" & RECSET(1)("currency_code") & "' AND base_currency = '" & lblCur(0).Caption & "' AND curr_start_date <= '" & Format(Now(), gDateFmt) & "' ORDER BY curr_start_date DESC"
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    txtItem(0).Text = Format(RECSET(1).fields(0).Value, "#0.00000000")
                Else
                    txtItem(0).Text = Format(0, "#0.00000000")
                End If
            End If
            
            'Journal combo box
            txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & fCompanyCode & " AND type = 'R' ORDER by journal_code"
            Call LoadBox(cmbJour, txtSQL, 0)
            If Len(Trim(gARJour)) > 0 Then
                Call ChooseText_wDash(cmbJour, gARJour)
            End If
        End If
        
        'Load Account combo box
        txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl WHERE company_code = " & fCompanyCode & " AND active=1 ORDER BY acc_no"
        Call LoadBox(cmbAcct, txtSQL, -1)
        'Default combo box selection
        If Len(gARPayment) > 0 Then
            Call ChooseText_wDash(cmbAcct, gARPayment)
        End If

    End If
    If Loading = True Then Exit Sub
    gCHANGE = True

End Sub

Private Sub flemnu_Click(Index As Integer)

    Select Case Index
    Case 0:     'Cancel
        Unload Me
    Case 1:     'Post/Clear Receivables
        If (cmbBatch.Text = "") Then Exit Sub
        Call PostReceivables
    End Select
    
End Sub

Private Sub Form_Activate()
Dim txtSQL$
     
    Loading = False
    
    'Load batch combo box
    txtSQL$ = "SELECT DISTINCT batch_no, CONVERT(varchar, batch_no) + ' - ' + user_id FROM receivable WHERE company_code = " & gCoID & " AND office_id = " & gOffID & " AND batch_type = 'P' ORDER BY batch_no"
    Call LoadBox(cmbBatch, txtSQL, 0)

    
End Sub

Private Sub Form_Load()
Dim txtSQL$

    Loading = True
        
    Call InitForm(Me)
    Call PlaceForm(Me)
  
    'Set grid defaults
    grd.Cols = 10
    grd.ColWidth(0) = 0
    grd.ColWidth(1) = 180   'x
    grd.ColWidth(2) = 900   'Reservation#
    grd.ColWidth(3) = 900   'Transaction#
    grd.ColWidth(4) = 1000  'Amount
    grd.ColWidth(5) = 750   'Currency
    grd.ColWidth(6) = 1200  'Amount To Apply
    grd.ColWidth(7) = 1500  'Cheque#
    grd.ColAlignment(7) = flexAlignRightCenter
    grd.ColWidth(8) = 2800  'Customer Name
    grd.ColAlignment(8) = flexAlignRightCenter
    grd.ColWidth(9) = 600   'Customer#
    
    'Retrieve default currency of company
    txtSQL$ = "SELECT currency_code FROM company WHERE company_code = " & gCoID
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        lblCur(0).Caption = RECSET(0)("currency_code")
    End If
    
    gCHANGE = False
    
End Sub

Private Sub Form_Resize()

    Call ResizeMe(Me)
    
End Sub

Private Sub grd_Click()
    If Loading Then Exit Sub
    'Place enterable text box into correct grid position
    If grd.row > 0 Then
        If (grd.col = 6 Or grd.col = 7) Then
            'if editing textbox already on grid, transfer contents into original cell
            If txt.Tag <> "" Then
                FillCell txt.Tag, txt.Text
            End If
            'move editing textbox onto cell
            txt.Move grd.Left + grd.CellLeft, grd.Top + grd.CellTop, grd.cellwidth - 10, grd.cellheight - 10
            'fill textbox with cell contents
            txt.Text = grd.TextMatrix(grd.row, grd.col)
            'make textbox visible
            txt.Visible = True
            'store coordinates of grid cell in textbox.tag property
            txt.Tag = grd.row & "," & grd.col
            'activate the text caret
            txt.SetFocus
        ElseIf grd.col = 1 Then 'Select/Deselect row
            If grd.TextArray(grd.row * grd.Cols + 1) = "" Then
                grd.Text = "x"
            Else
                grd.Text = ""
            End If
        End If
    End If
    Call calCredit
End Sub
Public Sub FillCell(ByVal strCoords As String, strText As String)
    Dim arrCoords() As String
    
    'get cell coordinates
    arrCoords = Split(strCoords, ",")
    'put the edited text into the cell
    grd.TextMatrix(arrCoords(0), arrCoords(1)) = strText
End Sub

Private Sub txt_GotFocus()
    txt.SelStart = 0
    txt.SelLength = Len(txt)
End Sub

Private Sub txt_KeyPress(KeyAscii As Integer)
    Dim i As Integer
    'check if enter pressed
    If KeyAscii = 13 Then
        'fill cell
        FillCell txt.Tag, txt.Text
        'Set selected grid cell(s) with value from text box
        If grd.rowsel > 0 And grd.ColSel > 1 Then
            For i = grd.row To grd.rowsel
                grd.TextMatrix(i, grd.col) = txt.Text
            Next i
        End If
        'clear tag
        txt.Tag = ""
        txt.Visible = False
    End If
End Sub

Private Sub txtItem_LostFocus(Index As Integer)
    If Loading Then Exit Sub

    If Index = 0 Or Index = 7 Then
        txtItem(0).Text = Format(txtItem(0).Text, "#0.00000000")
        txtItem(7).Text = Format(txtItem(7).Text, "#0.00")
        If Val(txtItem(0).Text) > 0 Then
            lbl(8).Caption = Format(Val(txtItem(7).Text) / Val(txtItem(0).Text), "#0.00")
        End If
    End If
    Call calCredit
End Sub
