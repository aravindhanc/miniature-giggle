VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCreditRecTr 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Record Credit Card Transaction"
   ClientHeight    =   6150
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   8205
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   8205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   8205
      TabIndex        =   27
      Top             =   5535
      Width           =   8205
      Begin VB.CommandButton cmd 
         Caption         =   "&Save"
         Height          =   375
         Index           =   0
         Left            =   5280
         TabIndex        =   23
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmd 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   2
         Left            =   6840
         TabIndex        =   24
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.ComboBox cmbMarket 
      Height          =   315
      Left            =   5520
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   240
      Width           =   2535
   End
   Begin VB.ComboBox cmbType 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   2415
   End
   Begin VB.ComboBox cmbComp 
      Height          =   315
      Left            =   3000
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   3480
      Width           =   3015
   End
   Begin VB.Frame Frame2 
      Height          =   1695
      Left            =   0
      TabIndex        =   7
      Top             =   3840
      Width           =   3975
      Begin VB.TextBox txtItem 
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   960
         Width           =   2505
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         Height          =   255
         Index           =   6
         Left            =   1320
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1545
      End
      Begin VB.ComboBox cmbJour 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   240
         Width           =   2535
      End
      Begin VB.ComboBox cmbJType 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   600
         Width           =   2535
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Trans:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   14
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Account #:"
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   12
         Top             =   960
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Journal:"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Journal &Type:"
         Height          =   375
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   600
         Width           =   1095
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1695
      Left            =   4200
      TabIndex        =   16
      Top             =   3840
      Width           =   3975
      Begin VB.ComboBox cmbApply 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   600
         Width           =   2655
      End
      Begin VB.TextBox txtItem 
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   0  'None
         Height          =   255
         Index           =   1
         Left            =   1200
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1545
      End
      Begin VB.ComboBox cmbAcct 
         Height          =   315
         Left            =   1200
         TabIndex        =   18
         Text            =   "cmbAcct"
         Top             =   240
         Width           =   2655
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Apply &To:"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   19
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "Trans:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   21
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label lbl 
         Alignment       =   1  'Right Justify
         Caption         =   "&Account:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.CheckBox chkSel 
      Caption         =   "S&elect All"
      Height          =   255
      Left            =   6840
      TabIndex        =   26
      Top             =   2880
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdCCTRans 
      Height          =   2175
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   3836
      _Version        =   393216
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Market"
      Height          =   255
      Index           =   8
      Left            =   4800
      TabIndex        =   2
      Top             =   240
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Card &Type"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label lbl 
      Caption         =   "&Com&pany"
      Height          =   375
      Index           =   0
      Left            =   2175
      TabIndex        =   5
      Top             =   3480
      Width           =   735
   End
   Begin VB.Label lblInfo 
      ForeColor       =   &H00FF0000&
      Height          =   495
      Left            =   120
      TabIndex        =   25
      Top             =   2880
      Width           =   6495
   End
   Begin VB.Menu mnu 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu flemnu 
         Caption         =   "&Save"
         Index           =   0
      End
      Begin VB.Menu flemnu 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu flemnu 
         Caption         =   "&Close"
         Index           =   2
      End
   End
   Begin VB.Menu mnu 
      Caption         =   "&Sort"
      Index           =   1
      Begin VB.Menu srtmnu 
         Caption         =   "By &Date"
         Checked         =   -1  'True
         Index           =   0
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Credit Card &Type"
         Index           =   1
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By Cardholder &Name"
         Index           =   2
      End
      Begin VB.Menu srtmnu 
         Caption         =   "By &Market"
         Index           =   3
      End
   End
End
Attribute VB_Name = "frmCreditRecTr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Integer
Dim clp$

Const vALL = "[All]"
  
Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
    
    i = Trim$(cmbAcct.Text)
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND account_number LIKE '" & i & "%' AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    
End Sub

Private Sub chkSel_Click()
    Dim i As Integer
    If chkSel.Value = vbChecked Then
        For i = grdCCTRans.Row To grdCCTRans.Rows - 1
           grdCCTRans.TextArray(i * grdCCTRans.Cols + 1) = "x"
        Next i
    Else
        For i = grdCCTRans.Row To grdCCTRans.Rows - 1
           grdCCTRans.TextArray(i * grdCCTRans.Cols + 1) = ""
        Next i
    End If
    
End Sub

Private Sub cmbAcct_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        cmbAcct_LostFocus
    End If
    
End Sub

Private Sub cmbAcct_LostFocus()

    If cmbAcct.ListIndex = -1 Then
        If cmbAcct.Text = "" Then Exit Sub
        SelectAcct
        cmbAcct.SetFocus
        SendKeys "{DOWN}"
    End If
    
End Sub

Private Sub cmbComp_Click()
Dim txtSQL$

    cmbJour.clear
    cmbJType.clear
    cmbAcct.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_code + '-' + description FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND type = 'R' ORDER by journal_code"
        Call LoadBox(cmbJour, txtSQL, 0)
    End If
    load_Account
    load_JournalType
    
    If Loading Then Exit Sub
  
End Sub

Private Sub cmbJour_Click()
Dim txtSQL$

    txtSQL$ = "SELECT account_number + '-' + description, debit_credit, open_sw FROM journal WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
    If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
        txtItem(0).Text = RECSET(0).Fields(0).Value
        If RECSET(0).Fields(1).Value = "C" Then
            txtItem(6).Text = "Credit"
            txtItem(6).Tag = "C"
        ElseIf RECSET(0).Fields(1).Value = "D" Then
            txtItem(6).Text = "Debit"
            txtItem(6).Tag = "D"
        End If
        If RECSET(0).Fields(2).Value = "1" Then
            cmbJour.Tag = 1
        Else
            cmbJour.Tag = 0
        End If
    End If
        If txtItem(6).Text = "Credit" Then
            txtItem(1).Text = "Debit"
            txtItem(1).Tag = "D"
        ElseIf txtItem(6).Text = "Debit" Then
            txtItem(1).Text = "Credit"
            txtItem(1).Tag = "C"
        End If
    If Loading Then Exit Sub
    Call load_JournalType
End Sub

Private Sub cmbMarket_Click()
    
    If Loading Then Exit Sub
    
    Call LoadTransactions
    
End Sub


Private Sub cmbType_Click()

    If Loading Then Exit Sub
    
    Call LoadTransactions
    
End Sub

Private Sub cmd_Click(Index As Integer)

    Call flemnu_Click(Index)
    
End Sub

Private Sub flemnu_Click(Index As Integer)
Dim txtSQL$
Dim NewTN As Long
Dim cust As Long
Dim sDC As String
Dim sDC1 As String
Dim form_date As String
Dim jType As String
Dim i As Integer

    Select Case Index
    Case 0:     'Save
        If cmbAcct.ListIndex < 0 Then Exit Sub
        
        If txtItem(6).Text = "Debit" Then
            sDC = "D"
            sDC1 = "C"
        ElseIf txtItem(6).Text = "Credit" Then
            sDC = "C"
            sDC1 = "D"
        End If
        
        If cmbJType.ListIndex > -1 Then
            jType = Trim$(Left$(cmbJType.Text, InStr(cmbJType.Text, "-") - 1))
        Else
            jType = ""
        End If
                
        gDB.BeginTrans
        For i = 1 To grdCCTRans.Rows - 1
            If Trim$(grdCCTRans.TextMatrix(i, 1)) = "x" Then
                txtSQL$ = "SELECT customer_id FROM trip_header WHERE trip_id = " & Val(grdCCTRans.TextMatrix(i, 6))
                If ATTEMPT(1, QUERY, txtSQL$, False) > 0 Then
                    cust = RECSET(1).Fields(0).Value
                Else
                    cust = 0
                End If
                
                txtSQL$ = "SELECT transaction_id, cardnumber, expirationdate, cardtype, cardholder, actioncode, transactionamount, authorizedamount, folioorticketnumber, employeeid, transactionclosedate, transactionopendate, transactionauthdate, merchantid, approvalcode, responsecode, cardholderaddress, cardholderzip, status1"
                txtSQL$ = txtSQL & " FROM credit_card WHERE transaction_id = " & grdCCTRans.RowData(i)
                If ATTEMPT(1, QUERY, txtSQL, False) > 0 Then
                    NewTN = GetId("TRANSACTION")
                    If NewTN <= 0 Then
                        gDB.RollbackTrans
                        MsgBox "Error Saving Transaction.  Please Try Again.", vbExclamation, GetAppTitle
                        SetMousePointer vb6Default
                        Exit Sub
                    End If
                    txtSQL$ = "INSERT INTO transaction_file"
                    txtSQL$ = txtSQL$ & "("
                    txtSQL$ = txtSQL$ & "transaction_number, transaction_date,company_code, "
                    txtSQL$ = txtSQL$ & "journal_code, journal_type, "
                    txtSQL$ = txtSQL$ & "supplier_customer, supplier, customer, "
                    txtSQL$ = txtSQL$ & "name, status1, open_item, "
                    txtSQL$ = txtSQL$ & "currency_code, exchange, check_MCO, "
                    txtSQL$ = txtSQL$ & "gross, net, description, "
                    txtSQL$ = txtSQL$ & "debit_credit, paid_amt, "
                    txtSQL$ = txtSQL$ & "due_date, address_1, address_2, creator_id"
                    txtSQL$ = txtSQL$ & ") VALUES ("
                    txtSQL$ = txtSQL$ & "" & NewTN & ", "
                    txtSQL$ = txtSQL$ & "'" & Format(Now, "Short Date") & "', "
                    txtSQL$ = txtSQL$ & "" & cmbComp.ItemData(cmbComp.ListIndex) & ", "
                    txtSQL$ = txtSQL$ & "'" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "', "
                    txtSQL$ = txtSQL$ & "'" & jType & "', "
                    txtSQL$ = txtSQL$ & "'C', 0, " & cust & ", "
                    txtSQL$ = txtSQL$ & "'" & FixQuote(RECSET(1)("cardholder")) & "',"
                    txtSQL$ = txtSQL$ & "0, 0, "
                    txtSQL$ = txtSQL$ & "'AUD', "
                    txtSQL$ = txtSQL$ & "1, " 'exchange
                    txtSQL$ = txtSQL$ & "'" & Trim$(FixQuote(RECSET(1)("cardnumber"))) & "', " 'checkMCO
                    txtSQL$ = txtSQL$ & "CONVERT(money, '" & Trim$(RECSET(1)("authorizedamount")) & "'), " 'gross
                    txtSQL$ = txtSQL$ & "CONVERT(money, '" & Trim$(RECSET(1)("authorizedamount")) & "'), "
                    txtSQL$ = txtSQL$ & "'Approval Code: " & Trim$(RECSET(1)("approvalcode")) & " Exp: " & Trim$(RECSET(1)("expirationdate")) & "', "
                    txtSQL$ = txtSQL$ & "'" & Trim$(Left$(txtItem(6).Text, 1)) & "', "
                    txtSQL$ = txtSQL$ & "0, " 'paid_amt
                    txtSQL$ = txtSQL$ & "'', " ' due_date
                    txtSQL$ = txtSQL$ & "'" & FixQuote(RECSET(1)("cardholderaddress")) & "',"
                    txtSQL$ = txtSQL$ & "'" & FixQuote(RECSET(1)("cardholderzip")) & "',"
                    txtSQL$ = txtSQL$ & "'" & FixQuote(gUSRID) & "'"
                    txtSQL$ = txtSQL$ & ")"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
        
                    txtSQL$ = "INSERT INTO transaction_detail "
                    txtSQL$ = txtSQL$ & "("
                    txtSQL$ = txtSQL$ & "transaction_number, leg_number, "
                    txtSQL$ = txtSQL$ & "debit_credit, account_number, "
                    txtSQL$ = txtSQL$ & "apply_to, ref_number, transaction_type, "
                    txtSQL$ = txtSQL$ & "description, app_local, app_us, created_by "
                    txtSQL$ = txtSQL$ & ")"
                    txtSQL$ = txtSQL$ & " VALUES "
                    txtSQL$ = txtSQL$ & "("
                    txtSQL$ = txtSQL$ & "" & NewTN & ", "
                    txtSQL$ = txtSQL$ & "0, " 'leg_number
                    txtSQL$ = txtSQL$ & " '" & sDC & "', "
                    txtSQL$ = txtSQL$ & "'" & mId(txtItem(0).Text, 1, InStr(1, txtItem(0).Text, "-") - 1) & "', "
                    txtSQL$ = txtSQL$ & "'T'," 'apply_to
                    txtSQL$ = txtSQL$ & "'" & Trim$(RECSET(1)("employeeid")) & "', "
                    txtSQL$ = txtSQL$ & "'', "  'transaction_type
                    txtSQL$ = txtSQL$ & "'CC Payment  on " & Trim$(RECSET(1)("transactionauthdate").Value) & "' , "
                    txtSQL$ = txtSQL$ & "CONVERT(money, '" & Trim$(RECSET(1)("authorizedamount")) & "'), CONVERT(money, '" & Trim$(RECSET(1)("authorizedamount")) & "'), 2"
                    txtSQL$ = txtSQL$ & ")"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
            
                    txtSQL$ = "INSERT INTO transaction_detail "
                    txtSQL$ = txtSQL$ & "("
                    txtSQL$ = txtSQL$ & "transaction_number, leg_number, "
                    txtSQL$ = txtSQL$ & "debit_credit, account_number, "
                    txtSQL$ = txtSQL$ & "apply_to, ref_number, transaction_type, "
                    txtSQL$ = txtSQL$ & "description, app_local, app_us, created_by"
                    txtSQL$ = txtSQL$ & ") VALUES ("
                    txtSQL$ = txtSQL$ & "" & NewTN & ", 1, '" & sDC1 & "', '" & mId(cmbAcct.Text, 1, InStr(1, cmbAcct.Text, "-") - 1) & "', "
                    If cmbApply.ListIndex = 0 Or cmbApply.ListIndex = 1 Then
                        txtSQL$ = txtSQL$ & "'B'," 'apply_to
                    Else
                        txtSQL$ = txtSQL$ & "'M'," 'apply_to
                    End If
                    txtSQL$ = txtSQL$ & "'" & Trim$(grdCCTRans.TextMatrix(i, 6)) & "', "
                    If cmbApply.ListIndex = 0 Then
                        txtSQL$ = txtSQL$ & "'P'," 'transaction_type
                    ElseIf cmbApply.ListIndex = 1 Then
                        txtSQL$ = txtSQL$ & "'N'," 'transaction_type
                    Else
                        txtSQL$ = txtSQL$ & "'', "  'transaction_type
                    End If
                    txtSQL$ = txtSQL$ & "'" & FixQuote(RECSET(1)("cardholder")) & " CC Payment  on " & Trim$(RECSET(1)("transactionauthdate").Value) & "' , "
                    txtSQL$ = txtSQL$ & "CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), 1"
                    txtSQL$ = txtSQL$ & ")"
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                
                    If cmbApply.ListIndex = 0 And IsNumeric(RECSET(1)("employeeid")) Then   'Change booking status
                        txtSQL$ = "SELECT status1, totRec, payment_code, market_code, trip_source, sale_curr, exchange FROM trip_header WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                        If ATTEMPT(2, QUERY, txtSQL$, False) > 0 Then
                            If RECSET(2)("trip_source") <> 1 Then    'Do Not Update trip_header for Group Reservations
                                If RECSET(2)("status1") = "Q" Then    'Quote
                                    txtSQL$ = "UPDATE trip_header SET status1 = 'O', option_date = GETDATE(), payment_code = 2 WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                        gDB.RollbackTran
                                        SetMousePointer vb6Default
                                        Exit Sub
                                    End If
                                    txtSQL$ = "exec usp_trip_total " & CLng(RECSET(1)("employeeid"))
                                    If ATTEMPT(0, STOREDPROC, txtSQL$, False) < 0 Then
                                        gDB.RollbackTrans
                                        SetMousePointer vb6Default
                                        Exit Sub
                                    End If
                                ElseIf RECSET(2)("status1") = "O" And RECSET(2)("totREC") <= 0 Then    'Tagged as Operation but no money received
                                    txtSQL$ = "UPDATE trip_header SET option_date = GETDATE() WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                        gDB.RollbackTrans
                                        SetMousePointer vb6Default
                                        Exit Sub
                                    End If
                                End If
                            End If
                            'Payment to Booking, Add to Total Received
                            If RECSET(2)("trip_source") <> 1 Then    'Do Not Update trip_header for Group Reservations
                                If Trim$(RECSET(2)("sale_curr")) <> gCurr Then
                                    'txtSQl$ = "UPDATE trip_header SET totRec = totRec + CONVERT(money, '" & Format(RECSET(1)("authorizedamount") / RECSET(2)("exchange"), "0.00; -0.00") & "'), totRecf = totRecf + CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), status2 = 'CI' WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                    txtSQL$ = "UPDATE trip_header SET totRec = totRec + CONVERT(money, '" & Format(RECSET(1)("authorizedamount") / RECSET(2)("exchange"), "0.00; -0.00") & "'), totRecf = totRecf + CONVERT(money, '" & RECSET(1)("authorizedamount") & "') WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                Else
                                    'txtSQl$ = "UPDATE trip_header SET totRec = totRec + CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), totRecf = totRecf + CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), status2 = 'CI' WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                    txtSQL$ = "UPDATE trip_header SET totRec = totRec + CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), totRecf = totRecf + CONVERT(money, '" & RECSET(1)("authorizedamount") & "') WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                End If
                            Else
                                If Trim$(RECSET(2)("sale_curr")) <> gCurr Then
                                    txtSQL$ = "UPDATE trip_header SET totRec = totRec + CONVERT(money, '" & Format(RECSET(1)("authorizedamount") / RECSET(2)("exchange"), "0.00; -0.00") & "'), totRecf = totRecf + CONVERT(money, '" & RECSET(1)("authorizedamount") & "') WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                Else
                                    txtSQL$ = "UPDATE trip_header SET totRec = totRec + CONVERT(money, '" & RECSET(1)("authorizedamount") & "'), totRecf = totRecf + CONVERT(money, '" & RECSET(1)("authorizedamount") & "') WHERE trip_id = " & CLng(RECSET(1)("employeeid"))
                                End If
                            End If
                            If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                                gDB.RollbackTrans
                                SetMousePointer vb6Default
                                Exit Sub
                            End If
                        End If
                    End If
            
                    txtSQL = "DELETE FROM credit_card WHERE transaction_id = " & grdCCTRans.RowData(i)
                    If ATTEMPT(0, TRANSACTION, txtSQL$, False) < 0 Then
                        gDB.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If
        Next i
        gDB.CommitTrans
        Call MsgBox("Data Sucessfully Saved.", vbOKOnly, GetAppTitle)
        
        Call LoadTransactions
                
    Case 1:     'Dash
    
    Case 2:
        Unload Me
        
    End Select
    
End Sub

Private Sub Form_Activate()

    If Loading Then
        Call LoadTransactions
        Loading = False
    End If
    
End Sub

Private Sub Form_Load()
    Dim txtSQL$
    SetMousePointer vb6Hourglass
    
    Loading = True
    grdCCTRans.Cols = 9
    grdCCTRans.Row = 0
    grdCCTRans.ColWidth(0) = 200
    grdCCTRans.ColWidth(1) = 200
    grdCCTRans.ColWidth(2) = 900
    grdCCTRans.ColWidth(3) = 1500
    grdCCTRans.ColWidth(4) = 500
    grdCCTRans.ColWidth(5) = 1500
    grdCCTRans.ColWidth(6) = 500
    grdCCTRans.ColWidth(7) = 800
    grdCCTRans.ColWidth(8) = 2000

    txtSQL$ = "SELECT company_code, company_name FROM company ORDER by company_code"
    Call LoadBox(cmbComp, txtSQL, 0)
    If Val(gCoID) > 0 Then
        Call ChooseItem(cmbComp, CInt(gCoID))
    End If
    
    'fill cmbMarket
    txtSQL$ = "SELECT id, description FROM lookup "
    txtSQL$ = txtSQL$ & "WHERE type='MARKETING CODE' "
    txtSQL$ = txtSQL$ & "AND id > 0 "
    Call LoadBox_wText(cmbMarket, txtSQL, 0, "[All]")
   
    With cmbType
        .clear
        .AddItem "[All]"
        .AddItem "VI - Visa"
        .AddItem "MC - MasterCard"
        .AddItem "DS - Discover"
        .AddItem "AX - American Express"
        .AddItem "DC - Diners Club"
        .AddItem "CB - Carte Blanche"
        .AddItem "JC - Japanese Credit Bureau"
        .ListIndex = 0
    End With
    
    With cmbApply
        .AddItem "Reservation - Payment"
        .AddItem "Reservation - Notation"
        .AddItem "Miscellaneous"
        .ListIndex = 0
    End With

    SetMousePointer vb6Default
    
End Sub

Private Sub grdCCTRans_Click()

    If grdCCTRans.TextArray(grdCCTRans.Row * grdCCTRans.Cols + 1) = "" Then
        grdCCTRans.TextArray(grdCCTRans.Row * grdCCTRans.Cols + 1) = "x"
    Else
        grdCCTRans.TextArray(grdCCTRans.Row * grdCCTRans.Cols + 1) = ""
    End If

End Sub

Public Sub load_JournalType()
Dim txtSQL$

    cmbJType.clear
    If cmbJour.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, journal_type + '-' + description FROM journal_type WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND journal_code = '" & Left$(cmbJour.Text, (InStr(cmbJour.Text, "-")) - 1) & "'"
        Call LoadBox(cmbJType, txtSQL, 0)
    End If
    
End Sub

Public Sub load_Account()
Dim txtSQL$

    cmbAcct.clear
    If cmbComp.ListIndex > -1 Then
        txtSQL$ = "SELECT 0, account_number + ' - ' + description FROM gl WHERE company_code = " & cmbComp.ItemData(cmbComp.ListIndex) & " AND active = 1"
        Call LoadBox(cmbAcct, txtSQL, -1)
    End If
    
End Sub


Private Sub srtmnu_Click(Index As Integer)
Dim i As Integer

    SetMousePointer vb6Hourglass
    
    For i = 0 To 3
        If srtmnu(i).checked Then
            srtmnu(i).checked = False
            Exit For
        End If
    Next i

    srtmnu(Index).checked = True

    Call LoadTransactions

    SetMousePointer vb6Default
    
End Sub

Private Sub LoadTransactions()
Dim txtSQL$
Dim rcds&

    If cmbType.Text = vALL Then
        If cmbMarket.ListIndex > 0 Then
            txtSQL$ = "SELECT transaction_id,'',transactionopendate, cardholder, "
            txtSQL$ = txtSQL$ & "cardtype,cardnumber,employeeid, "
            txtSQL$ = txtSQL$ & "CONVERT(money, authorizedamount),market "
            txtSQL$ = txtSQL$ & "FROM credit_card , trip_header_view "
            txtSQL$ = txtSQL$ & "WHERE CONVERT(int, credit_card.employeeid) = trip_header_view.trip_id "
            txtSQL$ = txtSQL$ & "AND credit_card.status1 = 2 "
            txtSQL$ = txtSQL$ & "AND market_code = " & cmbMarket.ItemData(cmbMarket.ListIndex) & ""
        Else
            txtSQL$ = "SELECT transaction_id,'',transactionopendate, cardholder, "
            txtSQL$ = txtSQL$ & "cardtype,cardnumber,employeeid, "
            txtSQL$ = txtSQL$ & "CONVERT(money, authorizedamount), market "
            txtSQL$ = txtSQL$ & "FROM credit_card, trip_header_view "
            txtSQL$ = txtSQL$ & "WHERE CONVERT(int, credit_card.employeeid) = trip_header_view.trip_id "
            txtSQL$ = txtSQL$ & "AND credit_card.status1 = 2"
        End If
    Else    'particular cc_type
        If cmbMarket.ListIndex > 0 Then
            txtSQL$ = "SELECT transaction_id,'',transactionopendate, cardholder, "
            txtSQL$ = txtSQL$ & "cardtype,cardnumber,employeeid, "
            txtSQL$ = txtSQL$ & "CONVERT(money, authorizedamount),market "
            txtSQL$ = txtSQL$ & "FROM credit_card, trip_header_view "
            txtSQL$ = txtSQL$ & "WHERE CONVERT(int, credit_card.employeeid) = trip_header_view.trip_id "
            txtSQL$ = txtSQL$ & "AND credit_card.status1 = 2 "
            txtSQL$ = txtSQL$ & "AND cardtype='" & Trim$(Left$(cmbType.Text, 2)) & "'"
            txtSQL$ = txtSQL$ & "AND market_code =" & cmbMarket.ItemData(cmbMarket.ListIndex) & " "
        Else
            txtSQL$ = "SELECT transaction_id,'',transactionopendate, cardholder, "
            txtSQL$ = txtSQL$ & "cardtype,cardnumber,employeeid, "
            txtSQL$ = txtSQL$ & "CONVERT(money, authorizedamount),market "
            txtSQL$ = txtSQL$ & "FROM credit_card, trip_header_view "
            txtSQL$ = txtSQL$ & "WHERE CONVERT(int, credit_card.employeeid) = trip_header_view.trip_id "
            txtSQL$ = txtSQL$ & "AND credit_card.status1 = 2 "
            txtSQL$ = txtSQL$ & "AND cardtype='" & Trim$(Left$(cmbType.Text, 2)) & "' "
        End If
    End If
    If srtmnu(0).checked = True Then
        txtSQL$ = txtSQL$ & " order by transactionopendate"
    ElseIf srtmnu(1).checked = True Then
        txtSQL$ = txtSQL$ & " order by cardholder"
    ElseIf srtmnu(2).checked = True Then
        txtSQL$ = txtSQL$ & " order by cardtype"
    ElseIf srtmnu(3).checked = True Then
        txtSQL$ = txtSQL$ & " order by cardnumber"
    ElseIf srtmnu(4).checked = True Then
        txtSQL$ = txtSQL$ & " order by employeeid"
    ElseIf srtmnu(5).checked = True Then
        txtSQL$ = txtSQL$ & " order by amount"
    End If
    rcds& = LoadGrid(grdCCTRans, txtSQL$, "X" & vbTab & "Date" & vbTab & "Card Holder" & vbTab & "Type" & vbTab & "CC Number" & vbTab & "Ref #" & vbTab & "Amount" & vbTab & "Market")
    
End Sub
