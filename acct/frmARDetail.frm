VERSION 5.00
Begin VB.Form frmARDetail 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Split Transaction"
   ClientHeight    =   4380
   ClientLeft      =   570
   ClientTop       =   2460
   ClientWidth     =   5715
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4380
   ScaleWidth      =   5715
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "A&pply To"
      Height          =   1095
      Left            =   120
      TabIndex        =   4
      Top             =   480
      Width           =   2535
      Begin VB.OptionButton optApply 
         Caption         =   "Miscellaneous"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   7
         Tag             =   "M"
         Top             =   720
         Width           =   1335
      End
      Begin VB.OptionButton optApply 
         Caption         =   "Open Item"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   6
         Tag             =   "T"
         Top             =   480
         Width           =   1095
      End
      Begin VB.OptionButton optApply 
         Caption         =   "Reservation"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Tag             =   "B"
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.TextBox txtInfo 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   15
      Top             =   2040
      Width           =   5415
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   0
      ScaleHeight     =   615
      ScaleWidth      =   5715
      TabIndex        =   26
      Top             =   3765
      Width           =   5715
      Begin VB.CommandButton btnsel 
         Caption         =   "&OK"
         Height          =   375
         Index           =   0
         Left            =   3360
         TabIndex        =   24
         Top             =   120
         Width           =   975
      End
      Begin VB.CommandButton btnsel 
         Caption         =   "&Cancel"
         Height          =   375
         Index           =   1
         Left            =   4560
         TabIndex        =   25
         Top             =   120
         Width           =   975
      End
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   4200
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   1200
      TabIndex        =   21
      Top             =   3480
      Width           =   1305
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   840
      TabIndex        =   13
      Top             =   1680
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   1
      Left            =   4200
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   120
      Width           =   1425
   End
   Begin VB.TextBox txtItem 
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   1200
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   120
      Width           =   1065
   End
   Begin VB.ComboBox cmbDesc 
      Height          =   315
      Left            =   1200
      TabIndex        =   19
      Tag             =   "description"
      Text            =   "cmbDesc"
      Top             =   3120
      Width           =   4335
   End
   Begin VB.CommandButton cmdAudit 
      Caption         =   "Auto &Fill"
      Height          =   255
      Left            =   2400
      TabIndex        =   14
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Frame fraBooking 
      Caption         =   "&Effect on Reservation"
      Height          =   1095
      Left            =   3000
      TabIndex        =   8
      Top             =   480
      Width           =   2535
      Begin VB.OptionButton optBooking 
         Caption         =   "Supplier Refund"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   11
         Tag             =   "S"
         Top             =   720
         Width           =   1695
      End
      Begin VB.OptionButton optBooking 
         Caption         =   "Payment"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   9
         Tag             =   "P"
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optBooking 
         Caption         =   "Notation"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   10
         Tag             =   "N"
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.ComboBox cmbAcct 
      Height          =   315
      Left            =   1200
      TabIndex        =   17
      Tag             =   "account_number"
      Text            =   "cmbAcct"
      Top             =   2760
      Width           =   4335
   End
   Begin VB.Label lblCur 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   28
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label lblCur 
      Alignment       =   2  'Center
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   3000
      TabIndex        =   27
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Account:"
      Height          =   255
      Index           =   3
      Left            =   360
      TabIndex        =   16
      Top             =   2760
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Transaction:"
      Height          =   255
      Index           =   1
      Left            =   3120
      TabIndex        =   2
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Split Number:"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "&Description:"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   18
      Top             =   3120
      Width           =   975
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "A&mount:"
      Height          =   255
      Index           =   5
      Left            =   480
      TabIndex        =   20
      Top             =   3480
      Width           =   615
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Amount:"
      Height          =   255
      Index           =   6
      Left            =   3360
      TabIndex        =   22
      Top             =   3480
      Width           =   735
   End
   Begin VB.Label lbl 
      Alignment       =   1  'Right Justify
      Caption         =   "Res #:"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   615
   End
End
Attribute VB_Name = "frmARDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Loading As Boolean

Private Sub SelectAcct()
Dim txtSQL$
Dim i As String
Dim fx  As Integer

    fx = LoadedFormIndex("frmARTrans")
    i = Trim$(cmbAcct.Text)
    txtSQL$ = "SELECT 0, account_number + '-' + description as acc_no, account_number FROM gl " & _
        "WHERE company_code = " & _
        Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & _
        " AND account_number LIKE '" & FixQuote(i) & "%' AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
End Sub

Private Sub LoadAcct()
Dim txtSQL$
Dim fx  As Integer
    fx = LoadedFormIndex("frmARTrans")
    txtSQL$ = "SELECT account_number, account_number + '-' + description as acc_no FROM gl " & _
        "WHERE company_code = " & _
        Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & _
        " AND active=1 ORDER BY acc_no"
    Call LoadBox(cmbAcct, txtSQL, -1)
    If Len(gARPayment) > 0 And gMODIFYITEM = False Then
        Call ChooseText_wDash(cmbAcct, gARPayment)
    End If
    
End Sub
Private Sub btnsel_Click(Index As Integer)
    Dim txtSQL$
    Dim fx  As Integer
    fx = LoadedFormIndex("frmARTrans")
    
    Select Case Index
    Case 0:     'save
        If Validate_Data = True Then
            If cmbAcct.ListIndex = -1 Then
                MsgBox ("You must enter an account number before recording.")
                cmbAcct.SetFocus
                Exit Sub
            End If
            If Len(txtItem(5).Text) < 1 Then
                MsgBox ("You must enter an amount before saving.")
            End If
            
            If Forms(fx).txtItem(7).Text = "" Then
                Forms(fx).txtItem(7).Text = frmARDetail.txtItem(4).Text
            End If
            '////////////////////////////////////////////////////////
            If optApply(1).Value = True And optBooking(0).Value = True Then
                'here a check whether app_us or app_local match the rec transaction
                txtSQL$ = "SELECT app_us, app_local, paid_amt FROM transaction_detail_view"
                txtSQL$ = txtSQL$ & " WHERE transaction_number = " & Val(Trim$(txtItem(2).Text)) & " AND leg_number = 0"
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    If (RECSET(0)("app_local") <> Val(Trim$(txtItem(4).Text))) Or (RECSET(0)("app_us") <> Val(Trim$(txtItem(5).Text))) Then
                        If MsgBox("Amount of payment you entered for the foreign " & lblCur(0).Caption & " amount does not match the amount of original receivable transaction. Are you sure this is a right amount?", vbYesNo, GetAppTitle) = vbNo Then
                            Exit Sub
                        End If
                    End If
                End If
            End If
            '////////////////////////////////////////////////////////
            gCHANGEITEM = True
            Me.Hide
        End If
        
    Case 1:     'cancel
        gCHANGEITEM = False
        Unload Me
        
    End Select
   
End Sub
Private Sub cmbAcct_Click()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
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
Private Sub cmbDesc_Change()
    If Loading Then Exit Sub
    btnsel(0).enabled = True
End Sub
Private Sub cmdAudit_Click()
Dim txtSQL$
Dim s As String
Dim fx  As Integer

    fx = LoadedFormIndex("frmARTrans")

    If Len(Trim$(txtItem(2).Text)) < 1 Then Exit Sub
    If Validate_Data = True Then
        If optApply(0).Value = True Then            'Reservation
            txtSQL$ = "SELECT customer_id, name, group_name, (totPrice - totComm - totRec) AS totDue, address_1, address_2, address_3, city + ', ' + state + ' ' + zip AS address_4, company_code, trip_id, status, totPay, payment_code, sale_curr, exchange, (totPricef - totCommf - totRecf) AS totDuef FROM trip_header_acct_view WHERE trip_id = " & Trim$(txtItem(2).Text) & " "
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                'If 1st Split and no Customer has been selected, replace customer information on frmARTrans
                If Val(txtItem(0).Text) = 1 And optBooking(2).Value = False Then     'If leg = 1 and 'Payment or Notation
                    trans_ref.cust_sup = "C"
                    trans_ref.cust_sup_id = RECSET(0)("customer_id")
                    trans_ref.Name = Format(RECSET(0)("name"))
                    Forms(fx).txtRef.Text = trans_ref.Name
                    trans_ref.address_1 = Format(RECSET(0)("address_1"))
                    trans_ref.address_2 = Format(RECSET(0)("address_2"))
                    trans_ref.address_3 = Format(RECSET(0)("address_3"))
                    trans_ref.address_4 = Format(RECSET(0)("address_4"))
                End If
                'Display reservation information
                cmbDesc.clear
                If optBooking(0).Value = True Then
                    If RECSET(0)("payment_code") = 1 Then
                        s = "Cash"
                    Else
                        s = "Credit Card"
                    End If
                    Forms(fx).lblCur(1).Caption = RECSET(0)("sale_curr")
                    lblCur(1).Caption = RECSET(0)("sale_curr")
                    If gCurr <> RECSET(0)("sale_curr") Then
                        txtInfo.Text = "Res #: " & Format(RECSET(0)("trip_id")) & " - " & Format(RECSET(0)("group_name")) & vbTab & vbTab & "Status: " & Format(RECSET(0)("status")) & vbCrLf & "Payment Method: " & s & vbTab & vbTab & "Amount Due (" & RECSET(0)("sale_curr") & "): " & Format(RECSET(0)("totDuef"), "###0.00;-###0.00")
                        If Trim$(Split(Forms(fx).cmbCurr, "-")(0)) <> Trim$(RECSET(0)("sale_curr")) Then
                            'Replace Currency and Exchange for this transaction
                            Call ChooseText_wDash(Forms(fx).cmbCurr, RECSET(0)("sale_curr"))
                            Forms(fx).txtItem(4).Text = Format(RECSET(0)("exchange"), "0.00000000")
                            
                            lbl(3).Tag = Format(RECSET(0)("exchange"), "0.00000000")
                        End If
                        txtItem(4).Text = Format(RECSET(0)("totDuef"), "###0.00;-###0.00")
                        txtItem(5).Text = Format(RECSET(0)("totDue"), "###0.00;-###0.00")
                    Else
                        txtInfo.Text = "Res #: " & Format(RECSET(0)("trip_id")) & " - " & Format(RECSET(0)("group_name")) & vbCrLf & "Status: " & Format(RECSET(0)("status")) & "     Payment Method: " & s & "     Amount Due (" & RECSET(0)("sale_curr") & "): " & RECSET(0)("totDue")
                        txtItem(4).Text = Format(RECSET(0)("totDue"), "###0.00;-###0.00")
                        txtItem(5).Text = Format(RECSET(0)("totDue") / Val(lbl(3).Tag), "###0.00;-###0.00")
                    End If
                    cmbDesc.AddItem "Deposit - " & RECSET(0)("group_name") & " - " & Format(Now, gDateFmt)
                    cmbDesc.AddItem "Full Pay - " & RECSET(0)("group_name") & " - " & Format(Now, gDateFmt)
                ElseIf optBooking(1).Value = True Then
                    cmbDesc.AddItem "Full Pay - " & RECSET(0)("group_name")
                    If Val(Format(RECSET(0)("totDue"))) > 0 Then
                        txtItem(4).Text = Format(RECSET(0)("totDue"), "###0.00;-###0.00")
                        txtItem(5).Text = Format(RECSET(0)("totDue") / Val(lbl(3).Tag), "###0.00;-###0.00")
                    End If
                Else
                    cmbDesc.AddItem "Refund - " & RECSET(0)("group_name")
                    If Val(Format(RECSET(0)("totpay"))) > 0 Then
                        txtItem(4).Text = Format(RECSET(0)("totpay"), "###0.00;-###0.00")
                        txtItem(5).Text = Format(RECSET(0)("totpay") / Val(lbl(3).Tag), "###0.00;-###0.00")
                    End If
                End If
                cmbDesc.ListIndex = 0
            End If
        ElseIf optApply(1).Value = True Then 'open item
            txtSQL = "SELECT customer_id, supplier_id, name, cust_address1, cust_address2, cust_address3, cust_city + ', ' + cust_state + ' ' + cust_zip AS cust_address4, supp_address1, supp_address2, supp_address3, supp_city + ', ' + supp_state + ' ' + supp_zip AS supp_address4 FROM transaction_detail_view WHERE transaction_number = " & Trim$(txtItem(2).Text) & " AND leg_number = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                If Val(RECSET(0)("customer_id")) > 0 Then
                    trans_ref.cust_sup = "C"
                    trans_ref.cust_sup_id = RECSET(0)("customer_id")
                    trans_ref.Name = Format(RECSET(0)("name"))
                    Forms(fx).txtRef.Text = trans_ref.Name
                    trans_ref.address_1 = Format(RECSET(0)("cust_address1"))
                    trans_ref.address_2 = Format(RECSET(0)("cust_address2"))
                    trans_ref.address_3 = Format(RECSET(0)("cust_address3"))
                    trans_ref.address_4 = Format(RECSET(0)("cust_address4"))
                ElseIf Val(RECSET(0)("supplier_id")) > 0 Then
                    trans_ref.cust_sup = "S"
                    trans_ref.cust_sup_id = RECSET(0)("supplier_id")
                    trans_ref.Name = Format(RECSET(0)("name"))
                    Forms(fx).txtRef.Text = trans_ref.Name
                    trans_ref.address_1 = Format(RECSET(0)("supp_address1"))
                    trans_ref.address_2 = Format(RECSET(0)("supp_address2"))
                    trans_ref.address_3 = Format(RECSET(0)("supp_address3"))
                    trans_ref.address_4 = Format(RECSET(0)("supp_address4"))
                End If
            End If

            txtSQL = "SELECT app_us, acc_no, debit_credit, paid_amt, currency_code, exchange FROM transaction_detail_view WHERE transaction_number = " & Trim$(txtItem(2).Text) & " AND leg_number = 0"
            If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                txtItem(4).Text = (RECSET(0)("app_us") - RECSET(0)("paid_amt")) * RECSET(0)("exchange")
                cmbAcct.clear
                cmbAcct.AddItem RECSET(0).fields(1).Value
                cmbAcct.ListIndex = 0
                txtItem(1).enabled = True
                If RECSET(0).fields(2).Value = "D" Then
                    txtItem(1).Text = "Credit"
                    txtItem(1).Tag = "C"
                ElseIf RECSET(0).fields(2).Value = "C" Then
                    txtItem(1).Text = "Debit"
                    txtItem(1).Tag = "D"
                End If
                txtItem(1).enabled = False
                
                If gCurr <> RECSET(0)("currency_code") Then
                    If Trim$(Split(Forms(fx).cmbCurr, "-")(0)) <> Trim$(RECSET(0)("currency_code")) Then
                        'Replace Currency and Exchange for this transaction
                        Call ChooseText_wDash(Forms(fx).cmbCurr, RECSET(0)("currency_code"))
                        Forms(fx).txtItem(4).Text = Format(RECSET(0)("exchange"), "0.00000000")
                        Forms(fx).lblCur(1).Caption = RECSET(0)("currency_code")
                        lbl(3).Tag = Format(RECSET(0)("exchange"), "0.00000000")
                        lblCur(1).Caption = RECSET(0)("currency_code")
                    End If
                End If
                txtItem_LostFocus (4)
            Else
                Call MsgBox("Transaction not found, try again.", vbOKOnly, GetAppTitle)
                txtItem(2).Text = ""
                txtItem(2).SetFocus
            End If
        End If
    End If
End Sub
Private Sub Form_Activate()
Dim txtSQL$
Dim fx As Integer

    fx = LoadedFormIndex("frmARTrans")
    If Loading Then
        If optApply(0).Value = True Then
            If Val(Trim$(txtItem(2).Text)) > 0 Then
                txtSQL$ = "SELECT trip_id, group_name, status From trip_header_view1 Where trip_id = " & Trim$(txtItem(2).Text) & _
                " AND company_code = " & _
                Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex)
                If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
                    txtInfo.Text = "Res #: " & RECSET(0)("trip_id") & " - " & RECSET(0)("group_name") & vbCrLf & "Status: " & RECSET(0)("status") & " "
                End If
            End If
        End If
        lblCur(0).Caption = lblCur(0).Tag
        lblCur(1).Caption = lblCur(1).Tag
        Loading = False
    End If
End Sub
Private Sub Form_Load()
    Loading = True
    cmbDesc.clear
    cmbDesc.Text = Screen.ActiveForm.txtDesc.Text
    gCHANGEITEM = False
    LoadAcct
End Sub
Private Sub optApply_Click(Index As Integer)
Dim i As Integer

    If optApply(0).Value = True Then
        fraBooking.enabled = True
        For i = 0 To 1
            optBooking(i).enabled = True
        Next i
        
        lbl(2).Caption = "Res #:"
        
        If gARPayment <> "" And gMODIFYITEM = False And optBooking(0).Value = True Then
            Call ChooseText_wDash(cmbAcct, gARPayment)
        ElseIf gARResNot <> "" And gMODIFYITEM = False And optBooking(1).Value = True Then
            Call ChooseText_wDash(cmbAcct, gARResNot)
        End If
    Else
        fraBooking.enabled = False
        For i = 0 To 1
            optBooking(i).enabled = False
        Next i
        
        lbl(2).Caption = "Trans #:"
        
        If gAROpen <> "" And gMODIFYITEM = False And optApply(1).Value = True Then
            Call ChooseText_wDash(cmbAcct, gAROpen)
        End If
    End If
    If Loading Then Exit Sub
    
    txtItem(2).Text = ""
    btnsel(0).enabled = True
    
End Sub
Private Sub optBooking_Click(Index As Integer)
    If Loading Then Exit Sub
    btnsel(0).enabled = True
    If optBooking(0).Value = True Then             'payment
        If gARPayment <> "" Then
            Call ChooseText_wDash(cmbAcct, gARPayment)
        End If
    ElseIf optBooking(0).Value = True Then        'Notation
        If gARResNot <> "" Then
            Call ChooseText_wDash(cmbAcct, gARResNot)
        End If
    Else                                            'Supplier Refund
        If gARSupRef <> "" Then
            Call ChooseText_wDash(cmbAcct, gARSupRef)
        End If
    End If
End Sub
Private Sub txtitem_Change(Index As Integer)
    If Loading Then Exit Sub
    btnsel(0).enabled = True
End Sub
Private Sub txtItem_GotFocus(Index As Integer)
    'select text on focus
    txtItem(Index).SelStart = 0
    txtItem(Index).SelLength = Len(txtItem(Index))
End Sub
Private Sub txtItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case Index
    Case 0, 1, 5:
        KeyAscii = 0
    Case 4:
        If KeyAscii = 13 Then
            Call txtItem_LostFocus(4)
        End If
    Case 2:
        'Allow Backspace key
        If KeyAscii = 8 Then
            Exit Sub
        End If
        'Only allow numbers between 0 and 9
        If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0

    End Select
    
End Sub
Private Sub txtItem_LostFocus(Index As Integer)
Dim Amt As Double
Dim cur As Double

    If Index = 4 Then
        If Not IsNumeric(txtItem(4).Text) Then
            'MsgBox ("Amount must be numeric.")
            Exit Sub
        Else
            Amt = Trim$(txtItem(4).Text)
            cur = lbl(3).Tag
            txtItem(4).Text = Format(txtItem(4).Text, "###0.00;-###0.00")
            txtItem(5).Text = Format(Amt / cur, "###0.00;-###0.00")
        End If
    End If
End Sub
Private Function Validate_Data()
    Dim txtSQL$
    Dim fx  As Integer
    
    fx = LoadedFormIndex("frmARTrans")
    
    If optApply(0).Value = True Then        'Reservation
        If Not IsNumeric(Trim$(txtItem(2).Text)) Then
            MsgBox "Reservation Numbers must be Numeric, try again.", vbOKOnly, GetAppTitle
            txtItem(2).Text = ""
            txtItem(2).SetFocus
            Validate_Data = False
            Exit Function
        End If
        If Len(txtItem(2).Text) < 1 Then
            MsgBox ("You must enter a reference number before saving.")
            Validate_Data = False
            Exit Function
        End If
        txtSQL$ = "SELECT trip_id, company_code, start_date FROM trip_header_view1 WHERE trip_id = " & Trim$(txtItem(2).Text) & " "
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("company_code") <> Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) Then
                MsgBox "Invalid Company", vbOKOnly, GetAppTitle
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Validate_Data = False
                Exit Function
            End If
            
            If optBooking(0).Value = True Then
                'Check if Start Date of Reservation is part of a closed month
                txtSQL$ = "SELECT month FROM balance WHERE company_code = " & Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) & " AND fiscal_year = '" & Year(Format(RECSET(0)("start_date"), gDateFmt)) & "' AND account_number = 'FISCAL' AND balance_type = 'A' AND month = " & Month(Format(RECSET(0)("start_date"), gDateFmt))
                If ATTEMPT(1, QUERY, txtSQL$, True) > 0 Then
                    MsgBox "The Departure Date for Reservation #" & txtItem(2).Text & " [" & Format(RECSET(0)("start_date"), gDateFmt) & "] is closed due to Month-End Closing.  Receivables cannot be Applied.", vbOKOnly, GetAppTitle
                    txtItem(2).Text = ""
                    Validate_Data = False
                    Exit Function
                End If
            End If
        Else
            MsgBox "Invalid reference number", vbOKOnly, GetAppTitle
            Validate_Data = False
            Exit Function
        End If
    ElseIf optApply(1).Value = True Then   'OpenItem
        If Len(txtItem(2).Text) < 1 Then 'Or Len(txtItem(5).Text) < 1 Then
            MsgBox "You must enter a reference number and amount before saving.", vbInformation, GetAppTitle
            Validate_Data = False
            Exit Function
        End If
        txtSQL$ = "SELECT company_code, type, open_item, app_local, app_us FROM transaction_detail_view WHERE transaction_number = " & Trim$(txtItem(2).Text) & " AND leg_number = 0"
        If ATTEMPT(0, QUERY, txtSQL$, True) > 0 Then
            If RECSET(0)("company_code") <> Forms(fx).cmbComp.ItemData(Forms(fx).cmbComp.ListIndex) Then
                MsgBox "This transaction was saved under a different company.  Please select another transaction.", vbOKOnly, GetAppTitle
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Validate_Data = False
                Exit Function
            End If
            If RECSET(0)("type") <> "R" Then
                MsgBox ("This is not a valid receivable transaction.")
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Validate_Data = False
                Exit Function
            End If
            If RECSET(0)("open_item") = False And Not gMODIFYITEM Then
                MsgBox ("This transaction has already been closed.")
                txtItem(2).Text = ""
                txtItem(2).SetFocus
                Validate_Data = False
                Exit Function
            End If
            
        Else
            MsgBox ("Transaction not found. Please try again.")
            txtItem(2).Text = ""
            txtItem(2).SetFocus
            Validate_Data = False
            Exit Function
        End If
    Else
    End If
    Validate_Data = True
End Function
